import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  Boxes,
  Check,
  ChevronDown,
  Download,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  History,
  Inbox,
  Layers,
  LayoutGrid,
  Link2,
  Loader2,
  Lock,
  MapPin,
  Menu,
  PackageCheck,
  Paperclip,
  RotateCcw,
  ShieldAlert,
  Sparkles,
  Trash2,
  Truck,
  Workflow,
  X,
} from 'lucide-react';
import { onAuthStateChanged, type User } from 'firebase/auth';
import { doc, onSnapshot } from 'firebase/firestore';
import {
  auth,
  db,
  isFirestoreQuotaExceeded,
  isQuotaExceededError,
  markFirestoreQuotaExceeded,
  subscribeQuotaExceeded,
} from './firebase';
import { DateMultiPicker, type AvailableDateOption } from './components/DateMultiPicker';
import { ExpedicaoDashboard } from './components/ExpedicaoDashboard';
import { FileDropZone } from './components/FileDropZone';
import { GeneralStockDashboard } from './components/GeneralStockDashboard';
import {
  clearJoelSession,
  hasActiveJoelSession,
  JoelAccessScreen,
} from './components/JoelAccessScreen';
import { OverviewDashboard } from './components/OverviewDashboard';
import { RecebimentoDashboard } from './components/RecebimentoDashboard';
import { SnapshotCompareView } from './components/SnapshotCompareView';
import { SorterDashboard, type SorterSubTab } from './components/SorterDashboard';
import type {
  C1KardexFileRecord,
  CriteriaConfig,
  ExpedicaoCloudSummary,
  ExpedicaoDestinoMappingConfig,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
  GlobalFilterState,
  ParsedWorkbookData,
  SavedSnapshot,
  SorterCriteriaConfig,
  SorterSavedSnapshot,
} from './types/warehouse';
import {
  createSampleSorterWorkbook,
  createSampleWorkbook,
  downloadTemplateXlsx,
} from './utils/demoData';
import {
  compactSheetForInventory,
  detectDefaultSectorCriteria,
  extractC1HistoryIndexFromSheet,
  extractTransientData,
  filterExtractionResult,
  findBestInventorySheetIndex,
  formatPtBrNumber,
  getSheetColumns,
  parseSpreadsheetFile,
} from './utils/excelParser';
import {
  exportExpedicaoDestinosToExcel,
  exportExpedicaoToExcel,
  extractExpedicaoFromSheet,
  findBestExpedicaoSheetIndex,
  getExpedicaoSummaryFromSnapshot,
} from './utils/expedicaoEngine';
import {
  applyOngoingDayCutoff,
  extractTransientDataForSnapshot,
} from './utils/inventoryComparison';
import { getRealWorldMonthlyTheme, type MonthlyVisualTheme } from './utils/monthlyTheme';
import {
  buildShareUrl,
  C1_KARDEX_DOC_ID,
  cacheCloudBundleRaw,
  clearCloudExpedicaoDestinoMapping,
  clearCloudGeneralStockReports,
  clearCloudPanelSnapshots,
  clearCloudSorterSnapshots,
  clearSessionReadCache,
  compactSnapshotForCloud,
  computeC1KardexSyncSignature,
  computeGeneralStockMappingHash,
  computeGeneralStockReportHash,
  computePickingSnapshotHash,
  computeSorterSnapshotHash,
  DEPARA_DOC_ID,
  EXP_DESTINOS_DEPARA_DOC_ID,
  GENERAL_STOCK_BUNDLE_FORMAT_VERSION,
  getPanelIdFromUrl,
  getSectorCloudPanelId,
  getTabDocIdForGeneralStock,
  getTabDocIdForSnapshots,
  getTabDocIdForSorter,
  hydrateC1KardexBundle,
  hydrateGeneralBundle,
  hydrateGeneralBundleWithOverflow,
  hydrateSnapshotsBundle,
  hydrateSnapshotsBundleWithOverflow,
  hydrateSorterBundle,
  hydrateSorterBundleWithOverflow,
  isReadOnlyQueryParam,
  loadCloudC1Kardex,
  loadCloudExpedicaoDestinoMapping,
  loadCloudGeneralStock,
  loadCloudGeneralStockReportDetail,
  loadCloudDeParaMapping,
  loadCloudPanelSnapshots,
  loadCloudSorterSnapshots,
  publishC1KardexToCloud,
  publishGeneralStockToCloud,
  publishSnapshotsToCloud,
  publishSorterSnapshotsToCloud,
  readCachedCloudC1Kardex,
  readCachedCloudGeneralStock,
  readCachedCloudPanelSnapshots,
  readCachedCloudSorterSnapshots,
  readCachedDeParaMapping,
  readCachedExpedicaoDestinoMapping,
  rehydrateCloudSnapshot,
  rehydrateDeParaDoc,
  rehydrateExpedicaoDestinoDeParaDoc,
  sanitizeFirestoreId,
  saveCloudExpedicaoDestinoMapping,
  SNAPSHOT_BUNDLE_FORMAT_VERSION,
  SORTER_BUNDLE_FORMAT_VERSION,
} from './utils/cloudSync';
import {
  detectDefaultSorterCriteria,
  extractSorterAnalytics,
  extractSorterAvailableDays,
  extractSorterRawRows,
  findBestSorterFGHSheetIndex,
} from './utils/sorterEngine';
import {
  compactGeneralStockFileRecord,
  detectGeneralStockFileKind,
  extractGeneralStockReportAnalytics,
  extractMappingFromWorkbook,
  findBestGeneralStockReportSheetIndex,
  getDefaultGeneralStockMapping,
  reprocessGeneralStockReportWithMapping,
} from './utils/generalStockEngine';
import {
  exportGeneralStockMappingToExcel,
  exportGeneralStockTabToExcel,
  exportRecebimentoTabToExcel,
  exportSorterTabToExcel,
  exportTransientTabToExcel,
} from './utils/tabExcelExport';
import {
  buildReportDateSnapshotId,
  clearAllGeneralStockFiles,
  clearAllSnapshots,
  clearAllSorterSnapshots,
  deduplicateGeneralStockFilesByReportDate,
  deduplicateSnapshotsByReportDate,
  deduplicateSorterSnapshotsByReportDate,
  deleteGeneralStockFileById,
  deleteSnapshotById,
  deleteSorterSnapshotById,
  detectIsoDateFromFilename,
  detectMaxCalendarDateFromSheet,
  findBaselineSnapshot,
  formatIsoDatePtBr,
  formatLocalDateIso,
  getGeneralStockReportDateKey,
  getSnapshotCutoffDateKey,
  getSnapshotReportDateKey,
  getSorterReportDateKey,
  getTodayIsoDate,
  isBaseline1311Snapshot,
  isNovember13Text,
  isPicking1311Baseline,
  loadAllC1KardexFiles,
  loadAllGeneralStockFiles,
  loadAllSnapshots,
  loadAllSorterSnapshots,
  loadGeneralStockMapping,
  saveC1KardexFile,
  saveGeneralStockFile,
  saveGeneralStockMapping,
  saveSnapshot,
  saveSorterSnapshot,
  sortSnapshotsChronologically,
  subtractDaysIso,
} from './utils/snapshotStorage';

type ModuleTab = 'estoque_geral' | 'inventario' | 'sorter' | 'recebimento' | 'expedicao';
type InventorySubTab = 'overview' | 'recovered';
type ExpedicaoSubTab = 'overview' | 'comparativo' | 'destinos' | 'recovered';
type GeneralStockSubTab = 'overview' | 'history';

const MODULE_TABS: {
  id: ModuleTab;
  label: string;
  subtitle: string;
  configured: boolean;
}[] = [
  {
    id: 'estoque_geral',
    label: 'ESTOQUE GERAL',
    subtitle: 'Visão consolidada do estoque por FASE · Relatório de Estoque CDA',
    configured: true,
  },
  {
    id: 'inventario',
    label: 'PICKING',
    subtitle: 'Posições transitórias (Colunas C, L e S) · Base 13/11 e Recuperados',
    configured: true,
  },
  {
    id: 'sorter',
    label: 'SORTER',
    subtitle: 'Colunas F, G, H e J (Sorters e Prazo) · Diferença e Alertas (48h / > 1 semana)',
    configured: true,
  },
  {
    id: 'recebimento',
    label: 'RECEBIMENTO',
    subtitle: 'Posições e histórico diário · Base inicial e comparativo entre datas',
    configured: true,
  },
  {
    id: 'expedicao',
    label: 'EXPEDIÇÃO',
    subtitle: 'Posições e histórico diário · Base inicial e comparativo entre datas',
    configured: true,
  },
];

const DEFAULT_CRITERIA: CriteriaConfig = {
  positionColLetter: 'C',
  quantityColLetter: 'L',
  dateColLetter: 'S',
  hasHeaderRow: true,
  positionMatchMode: 'transient',
  enabledFamilies: {
    PICSHORT: true,
    SUBIDA: true,
    RUA: true,
  },
  excludeZeroQty: false,
  minQty: '',
  maxQty: '',
  textFilter: '',
  alerts: {
    PICSHORT: null,
    SUBIDA: null,
    RUA: null,
  },
};

const DEFAULT_GLOBAL_FILTER: GlobalFilterState = {
  selectedDateKeys: [],
  position: 'ALL',
};

function normalizeRecebimentoSnapshot(snap: SavedSnapshot): SavedSnapshot {
  const c = snap.criteria;
  if (
    c?.positionMatchMode === 'recebimento' &&
    c.positionColLetter === 'C' &&
    c.quantityColLetter === 'L' &&
    c.dateColLetter === 'S'
  ) {
    return snap;
  }
  return {
    ...snap,
    criteria: {
      ...DEFAULT_CRITERIA,
      ...c,
      positionColLetter: 'C',
      quantityColLetter: 'L',
      dateColLetter: 'S',
      positionMatchMode: 'recebimento',
    },
  };
}

function normalizeRecebimentoSnapshots(list: SavedSnapshot[]): SavedSnapshot[] {
  return list.map(normalizeRecebimentoSnapshot);
}

function computeSectorSnapshotDerived(
  snapshotsList: SavedSnapshot[],
  activeId: string,
  beforeId: string,
  afterId: string,
  section: InventorySubTab,
  filterState: GlobalFilterState,
  defaultPositionMode: CriteriaConfig['positionMatchMode'] = 'all_positions',
  computeExtraction: boolean = true
) {
  const normalizedList =
    defaultPositionMode === 'recebimento'
      ? normalizeRecebimentoSnapshots(snapshotsList)
      : snapshotsList;
  const orderedSnapshots = sortSnapshotsChronologically(normalizedList);
  const baselineSnapshot = findBaselineSnapshot(orderedSnapshots);
  const latestSnapshot = orderedSnapshots[orderedSnapshots.length - 1] || null;
  const activeSnapshot =
    defaultPositionMode === 'recebimento'
      ? latestSnapshot || orderedSnapshots.find((s) => s.id === activeId) || null
      : orderedSnapshots.find((s) => s.id === activeId) || latestSnapshot || null;
  const beforeSnap =
    orderedSnapshots.find((s) => s.id === beforeId) ||
    baselineSnapshot ||
    orderedSnapshots[0] ||
    null;
  const afterSnap =
    defaultPositionMode === 'recebimento'
      ? latestSnapshot || orderedSnapshots.find((s) => s.id === afterId) || null
      : orderedSnapshots.find((s) => s.id === afterId) || latestSnapshot || null;
  const workbook = activeSnapshot?.workbook || null;
  const selectedSheetIndex = activeSnapshot?.selectedSheetIndex ?? 0;
  const criteria: CriteriaConfig = activeSnapshot?.criteria
    ? defaultPositionMode === 'recebimento'
      ? {
          ...DEFAULT_CRITERIA,
          ...activeSnapshot.criteria,
          positionColLetter: 'C',
          quantityColLetter: 'L',
          dateColLetter: 'S',
          positionMatchMode: 'recebimento',
        }
      : activeSnapshot.criteria
    : {
        ...DEFAULT_CRITERIA,
        positionMatchMode: defaultPositionMode,
      };
  const activeSheet = workbook?.sheets[selectedSheetIndex] || null;
  if (!computeExtraction || defaultPositionMode === 'expedicao') {
    return {
      orderedSnapshots,
      latestSnapshot,
      baselineSnapshot,
      activeSnapshot,
      beforeSnap,
      afterSnap,
      workbook,
      selectedSheetIndex,
      criteria,
      activeSheet,
      columns: [],
      extraction: null,
      filteredExtraction: null,
      availableDays: [] as AvailableDateOption[],
      availablePositions: [] as string[],
    };
  }
  const columns = activeSheet ? getSheetColumns(activeSheet, criteria.hasHeaderRow) : [];
  const rawExtraction = activeSheet ? extractTransientData(activeSheet, criteria) : null;
  const extraction =
    defaultPositionMode === 'recebimento'
      ? rawExtraction
      : rawExtraction && activeSnapshot
        ? applyOngoingDayCutoff(rawExtraction, activeSnapshot)
        : rawExtraction;

  const comparisonExtractions =
    defaultPositionMode !== 'recebimento' && section === 'recovered'
      ? orderedSnapshots
          .filter((snap) => snap && snap.id !== activeSnapshot?.id)
          .map((snap) => extractTransientDataForSnapshot(snap))
          .filter((x): x is NonNullable<typeof extraction> => Boolean(x))
      : [];

  const allExts = [extraction, ...comparisonExtractions].filter(
    (x): x is NonNullable<typeof extraction> => Boolean(x)
  );
  const dayMap = new Map<string, AvailableDateOption>();
  const codeSet = new Set<string>();
  for (const ext of allExts) {
    for (const d of ext.days) {
      if (!dayMap.has(d.key)) dayMap.set(d.key, d);
    }
    for (const rec of ext.records) {
      codeSet.add(rec.normalizedCode);
    }
  }
  const availableDays = Array.from(dayMap.values()).sort((a, b) => {
    if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
    return a.label.localeCompare(b.label, 'pt-BR');
  });
  const availablePositions = Array.from(codeSet).sort((a, b) =>
    a.localeCompare(b, 'pt-BR', { numeric: true })
  );
  const filteredExtraction = extraction
    ? filterExtractionResult(extraction, filterState)
    : null;

  return {
    orderedSnapshots,
    latestSnapshot,
    baselineSnapshot,
    activeSnapshot,
    beforeSnap,
    afterSnap,
    workbook,
    selectedSheetIndex,
    criteria,
    activeSheet,
    columns,
    extraction,
    filteredExtraction,
    availableDays,
    availablePositions,
  };
}

function buildRoundedWavySealPath(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  amp = 4.2,
  lobes = 12,
  samples = 180
): string {
  const cmds: string[] = [];
  for (let i = 0; i < samples; i++) {
    const theta = (Math.PI * 2 * i) / samples;
    const wave = Math.cos(lobes * theta);
    const x = cx + (rx + amp * wave) * Math.cos(theta);
    const y = cy + (ry + amp * wave) * Math.sin(theta);
    cmds.push(`${i === 0 ? 'M' : 'L'} ${x.toFixed(2)} ${y.toFixed(2)}`);
  }
  return `${cmds.join(' ')} Z`;
}

const SCALLOP_SEAL_PATH = buildRoundedWavySealPath(60, 50, 51.5, 41.5, 4.3, 12, 180);

interface SeasonalBrandLockupProps {
  variant: 'header' | 'watermark';
  theme: MonthlyVisualTheme;
}

const SeasonalBrandLockup: React.FC<SeasonalBrandLockupProps> = ({ variant, theme }) => {
  const isWatermark = variant === 'watermark';

  return (
    <div
      className={`inline-flex items-center select-none ${
        isWatermark ? 'gap-7 sm:gap-10' : 'gap-3.5'
      }`}
    >
      <svg
        viewBox="0 0 120 100"
        className={isWatermark ? 'h-44 w-52 sm:h-60 sm:w-72 shrink-0' : 'h-11 w-[54px] shrink-0'}
        aria-hidden="true"
      >
        <path d={SCALLOP_SEAL_PATH} fill="#FFFFFF" />
        <text
          x="60"
          y="64"
          textAnchor="middle"
          fill="#090B10"
          fontFamily="Georgia, Lora, serif"
          fontWeight="700"
          letterSpacing="-1"
        >
          <tspan fontSize="42">C</tspan>
          <tspan fontSize="29" dy="-4">&amp;</tspan>
          <tspan fontSize="42" dy="4">A</tspan>
        </text>
      </svg>

      <div
        className={`flex flex-col font-sans font-extrabold uppercase ${
          isWatermark
            ? 'text-5xl leading-[0.9] tracking-[0.08em] sm:text-7xl'
            : 'text-[16px] leading-[1.02] tracking-[0.1em]'
        }`}
      >
        <span className="text-white">{theme.lockupTop}</span>
        <span className="text-[#DFC48F]">{theme.lockupBottom}</span>
      </div>
    </div>
  );
};

const CeaSymbolBadge: React.FC<{
  bgColor?: string;
  sizeClass?: string;
  transparentBg?: boolean;
}> = ({ bgColor = '#18181B', sizeClass = 'h-12 w-14', transparentBg = false }) => {
  if (transparentBg) {
    return (
      <div
        className={`flex ${sizeClass} items-center justify-center shrink-0`}
        aria-label="C&A"
      >
        <svg viewBox="0 0 120 100" className="h-full w-full" aria-hidden="true">
          <path
            d={SCALLOP_SEAL_PATH}
            fill="transparent"
            stroke="#DFC48F"
            strokeWidth="3.6"
          />
          <text
            x="60"
            y="65"
            textAnchor="middle"
            fill="#F3E1B9"
            fontFamily="Georgia, Lora, serif"
            fontWeight="700"
            letterSpacing="-1"
          >
            <tspan fontSize="42">C</tspan>
            <tspan fontSize="29" dy="-4">&amp;</tspan>
            <tspan fontSize="42" dy="4">A</tspan>
          </text>
        </svg>
      </div>
    );
  }

  return (
    <div
      className={`flex ${sizeClass} items-center justify-center rounded-xl shadow-xs shrink-0`}
      style={{ backgroundColor: bgColor }}
      aria-label="C&A"
    >
      <svg viewBox="0 0 120 100" className="h-[78%] w-[84%]" aria-hidden="true">
        <path d={SCALLOP_SEAL_PATH} fill="#FFFFFF" />
        <text
          x="60"
          y="65"
          textAnchor="middle"
          fill={bgColor}
          fontFamily="Georgia, Lora, serif"
          fontWeight="700"
          letterSpacing="-1"
        >
          <tspan fontSize="42">C</tspan>
          <tspan fontSize="29" dy="-4">&amp;</tspan>
          <tspan fontSize="42" dy="4">A</tspan>
        </text>
      </svg>
    </div>
  );
};

class PanelErrorBoundary extends React.Component<
  { children: React.ReactNode },
  { hasError: boolean; message: string }
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error) {
    return { hasError: true, message: error?.message || 'Erro inesperado ao renderizar painel.' };
  }

  override render() {
    if (this.state.hasError) {
      return (
        <div className="flex min-h-screen items-center justify-center bg-[#090B10] p-6 text-slate-100">
          <div className="max-w-md rounded-2xl border border-red-500/30 bg-[#101217] p-6 text-center shadow-2xl">
            <h2 className="text-base font-bold text-white">Falha ao exibir o painel</h2>
            <p className="mt-2 text-xs text-slate-400">{this.state.message}</p>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="mt-4 rounded-full bg-blue-600 px-5 py-2 text-xs font-semibold text-white hover:bg-blue-500"
            >
              Recarregar página
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export default function App() {
  const [isUnlocked, setIsUnlocked] = useState<boolean>(() => hasActiveJoelSession());

  if (!isUnlocked) {
    return <JoelAccessScreen onAuthenticated={() => setIsUnlocked(true)} />;
  }

  const handleLockSession = () => {
    clearJoelSession();
    setIsUnlocked(false);
  };

  return (
    <PanelErrorBoundary>
      <AppContent onLockSession={handleLockSession} />
    </PanelErrorBoundary>
  );
}

function AppContent({ onLockSession }: { onLockSession: () => void }) {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const monthlyTheme = useMemo(() => getRealWorldMonthlyTheme(), []);

  const panelId = useMemo(() => getPanelIdFromUrl(), []);
  const isSharedLinkMode = useMemo(() => isReadOnlyQueryParam(), []);

  const initialCache = useMemo(() => {
    const picking = readCachedCloudPanelSnapshots(panelId);
    const sorter = readCachedCloudSorterSnapshots(panelId);
    const general = readCachedCloudGeneralStock(panelId);
    const rec = readCachedCloudPanelSnapshots(getSectorCloudPanelId(panelId, 'recebimento'));
    const exp = readCachedCloudPanelSnapshots(getSectorCloudPanelId(panelId, 'expedicao'));
    const c1Kardex = readCachedCloudC1Kardex();
    const mapping = general?.mapping || readCachedDeParaMapping() || getDefaultGeneralStockMapping();
    const rawGenReports = general?.reports && general.reports.length > 0 ? general.reports : [];
    const generalReports =
      rawGenReports.length > 0
        ? (mapping && mapping.rules.length > 0
            ? rawGenReports.map((r) => reprocessGeneralStockReportWithMapping(r, mapping))
            : rawGenReports)
        : [{
            id: 'geral-demo-init',
            label: 'Relatório de Estoque CDA (Demonstração)',
            uploadedAtIso: new Date().toISOString(),
            detectedDate: getTodayIsoDate(),
            workbook: createSampleWorkbook(),
            selectedSheetIndex: 0,
          }];
    const hasAnyCache = Boolean(
      (picking?.snapshots.length ?? 0) > 0 ||
        (sorter?.snapshots.length ?? 0) > 0 ||
        generalReports.length > 0 ||
        (mapping && mapping.rules.length > 0) ||
        (rec?.snapshots.length ?? 0) > 0 ||
        (exp?.snapshots.length ?? 0) > 0
    );
    return {
      picking,
      sorter,
      general,
      generalReports,
      mapping,
      rec,
      exp,
      c1Kardex,
      hasAnyCache,
    };
  }, [panelId]);

  const [currentUser, setCurrentUser] = useState<User | null>(() => auth.currentUser);
  const [snapshots, setSnapshots] = useState<SavedSnapshot[]>(
    () => initialCache.picking?.snapshots || []
  );
  const [cloudSnapshotHashes, setCloudSnapshotHashes] = useState<Map<string, string>>(() => {
    const map = new Map<string, string>();
    if (initialCache.picking?.formatVersion === SNAPSHOT_BUNDLE_FORMAT_VERSION) {
      for (const s of initialCache.picking?.snapshots || []) {
        map.set(sanitizeFirestoreId(s.id), computePickingSnapshotHash(s));
      }
    }
    return map;
  });
  const [hasCloudPanel, setHasCloudPanel] = useState(
    () => Boolean(initialCache.picking?.exists && (initialCache.picking?.snapshots.length ?? 0) > 0)
  );
  const [cloudPanelOwnerUid, setCloudPanelOwnerUid] = useState<string | null>(
    () => initialCache.picking?.ownerUid || null
  );
  const [storageReady, setStorageReady] = useState(true);
  const [bootstrapDone, setBootstrapDone] = useState(false);
  const [isSyncingCloud, setIsSyncingCloud] = useState(false);
  const [cloudError, setCloudError] = useState<string | null>(null);
  const [activeSnapshotId, setActiveSnapshotId] = useState<string>(() => {
    const list = sortSnapshotsChronologically(initialCache.picking?.snapshots || []);
    return list[list.length - 1]?.id || '';
  });
  const [beforeSnapshotId, setBeforeSnapshotId] = useState<string>(() => {
    const list = sortSnapshotsChronologically(initialCache.picking?.snapshots || []);
    return (findBaselineSnapshot(list) || list[0])?.id || '';
  });
  const [afterSnapshotId, setAfterSnapshotId] = useState<string>(() => {
    const list = sortSnapshotsChronologically(initialCache.picking?.snapshots || []);
    return list[list.length - 1]?.id || '';
  });
  const lastAutoSyncKeyRef = useRef<string>('');
  const lastPublishedDatesRef = useRef<string[]>([]);
  const cloudBootstrapOkRef = useRef({
    picking: true,
    sorter: true,
    general: true,
    rec: true,
    exp: true,
    c1Kardex: true,
  });

  const [quotaExceeded, setQuotaExceeded] = useState(isFirestoreQuotaExceeded());
  useEffect(() => {
    return subscribeQuotaExceeded(() => setQuotaExceeded(isFirestoreQuotaExceeded()));
  }, []);

  // Trata estouro de cota imediatamente (pausa rede do Firestore para evitar loop de backoff)
  const markQuotaStateIfNeeded = (err: unknown): boolean => {
    const isQuotaErr = isQuotaExceededError(err);
    if (isQuotaErr) {
      markFirestoreQuotaExceeded();
    }
    const isExceeded = isQuotaErr || isFirestoreQuotaExceeded();
    if (isExceeded && !quotaExceeded) setQuotaExceeded(true);
    return isExceeded;
  };

  // Isolated SORTER state (Colunas F, G, H + Alertas 48h / > 1 semana)
  const [sorterSnapshots, setSorterSnapshots] = useState<SorterSavedSnapshot[]>(
    () => initialCache.sorter?.snapshots || []
  );
  const [sorterCloudHashes, setSorterCloudHashes] = useState<Map<string, string>>(() => {
    const map = new Map<string, string>();
    for (const s of initialCache.sorter?.snapshots || []) {
      map.set(sanitizeFirestoreId(s.id), computeSorterSnapshotHash(s));
    }
    return map;
  });
  const [hasSorterCloudPanel, setHasSorterCloudPanel] = useState(
    () => Boolean(initialCache.sorter?.exists && (initialCache.sorter?.snapshots.length ?? 0) > 0)
  );
  const [sorterCloudOwnerUid, setSorterCloudOwnerUid] = useState<string | null>(
    () => initialCache.sorter?.ownerUid || null
  );
  const [isSyncingSorterCloud, setIsSyncingSorterCloud] = useState(false);
  const [activeSorterId, setActiveSorterId] = useState<string>(() => {
    const list = initialCache.sorter?.snapshots || [];
    return list[list.length - 1]?.id || '';
  });
  const lastAutoSorterSyncKeyRef = useRef<string>('');

  // Isolated ESTOQUE GERAL state (Relatório de Estoque CDA + De/Para)
  const [generalStockFiles, setGeneralStockFiles] = useState<GeneralStockFileRecord[]>(
    () => initialCache.generalReports
  );
  const [generalStockMapping, setGeneralStockMapping] =
    useState<GeneralStockMappingConfig | null>(() => initialCache.mapping || null);
  const generalStockMappingRef = useRef<GeneralStockMappingConfig | null>(
    initialCache.mapping || null
  );
  generalStockMappingRef.current = generalStockMapping;
  const [generalCloudHashes, setGeneralCloudHashes] = useState<Map<string, string>>(() => {
    const map = new Map<string, string>();
    for (const r of initialCache.general?.reports || []) {
      map.set(
        sanitizeFirestoreId(r.id),
        computeGeneralStockReportHash(r, initialCache.mapping || null)
      );
    }
    return map;
  });
  const [generalCloudMappingHash, setGeneralCloudMappingHash] = useState<string>(() =>
    initialCache.mapping ? computeGeneralStockMappingHash(initialCache.mapping) : ''
  );
  const [hasGeneralCloudPanel, setHasGeneralCloudPanel] = useState(() =>
    Boolean(
      initialCache.general?.exists &&
        (initialCache.generalReports.length > 0 || Boolean(initialCache.mapping))
    )
  );
  const [generalCloudOwnerUid, setGeneralCloudOwnerUid] = useState<string | null>(
    () => initialCache.general?.ownerUid || null
  );
  const [isSyncingGeneralCloud, setIsSyncingGeneralCloud] = useState(false);
  const [activeGeneralStockId, setActiveGeneralStockId] = useState<string>(() => {
    const list = initialCache.generalReports;
    return list[list.length - 1]?.id || '';
  });
  const [confirmClearGeneralStock, setConfirmClearGeneralStock] = useState(false);
  const generalUploadIntentRef = useRef<'auto' | 'mapping' | 'report'>('auto');
  const lastAutoGeneralSyncKeyRef = useRef<string>('');

  // Isolated RECEBIMENTO state (Mesmas regras de PICKING · Posições de Recebimento)
  const [recSnapshots, setRecSnapshots] = useState<SavedSnapshot[]>(
    () => normalizeRecebimentoSnapshots(initialCache.rec?.snapshots || [])
  );
  const [recCloudHashes, setRecCloudHashes] = useState<Map<string, string>>(() => {
    const map = new Map<string, string>();
    for (const s of initialCache.rec?.snapshots || []) {
      map.set(sanitizeFirestoreId(s.id), computePickingSnapshotHash(s));
    }
    return map;
  });
  const [hasRecCloudPanel, setHasRecCloudPanel] = useState(
    () => Boolean(initialCache.rec?.exists && (initialCache.rec?.snapshots.length ?? 0) > 0)
  );
  const [recCloudOwnerUid, setRecCloudOwnerUid] = useState<string | null>(
    () => initialCache.rec?.ownerUid || null
  );
  const [isSyncingRecCloud, setIsSyncingRecCloud] = useState(false);
  const [recActiveId, setRecActiveId] = useState<string>(() => {
    const list = initialCache.rec?.snapshots || [];
    return list[list.length - 1]?.id || '';
  });
  const [recBeforeId, setRecBeforeId] = useState<string>(() => {
    const list = initialCache.rec?.snapshots || [];
    return (findBaselineSnapshot(list) || list[0])?.id || '';
  });
  const [recAfterId, setRecAfterId] = useState<string>(() => {
    const list = initialCache.rec?.snapshots || [];
    return list[list.length - 1]?.id || '';
  });
  const [confirmClearRec, setConfirmClearRec] = useState(false);
  const lastAutoRecSyncKeyRef = useRef<string>('');

  // Isolated EXPEDIÇÃO state (Flexível · Histórico Diário + Comparativo)
  const [expSnapshots, setExpSnapshots] = useState<SavedSnapshot[]>(
    () => initialCache.exp?.snapshots || []
  );
  const [expCloudHashes, setExpCloudHashes] = useState<Map<string, string>>(() => {
    const map = new Map<string, string>();
    for (const s of initialCache.exp?.snapshots || []) {
      map.set(sanitizeFirestoreId(s.id), computePickingSnapshotHash(s));
    }
    return map;
  });
  const [hasExpCloudPanel, setHasExpCloudPanel] = useState(
    () => Boolean(initialCache.exp?.exists && (initialCache.exp?.snapshots.length ?? 0) > 0)
  );
  const [expCloudOwnerUid, setExpCloudOwnerUid] = useState<string | null>(
    () => initialCache.exp?.ownerUid || null
  );
  const [isSyncingExpCloud, setIsSyncingExpCloud] = useState(false);
  const [expActiveId, setExpActiveId] = useState<string>(() => {
    const list = initialCache.exp?.snapshots || [];
    return list[list.length - 1]?.id || '';
  });
  const [expBeforeId, setExpBeforeId] = useState<string>(() => {
    const list = initialCache.exp?.snapshots || [];
    return (findBaselineSnapshot(list) || list[0])?.id || '';
  });
  const [expAfterId, setExpAfterId] = useState<string>(() => {
    const list = initialCache.exp?.snapshots || [];
    return list[list.length - 1]?.id || '';
  });
  const [confirmClearExp, setConfirmClearExp] = useState(false);
  const lastAutoExpSyncKeyRef = useRef<string>('');
  const [expDestinoMapping, setExpDestinoMapping] =
    useState<ExpedicaoDestinoMappingConfig | null>(() => readCachedExpedicaoDestinoMapping());
  const [c1KardexFiles, setC1KardexFiles] = useState<C1KardexFileRecord[]>(
    () => initialCache.c1Kardex.files
  );
  const [cloudC1KardexSig, setCloudC1KardexSig] = useState<string>(
    () => initialCache.c1Kardex.sig
  );
  const [isSyncingC1Kardex, setIsSyncingC1Kardex] = useState(false);
  const lastAutoC1SyncKeyRef = useRef<string>('');

  const [activeModuleTab, setActiveModuleTab] = useState<ModuleTab>('estoque_geral');
  const [generalExpanded, setGeneralExpanded] = useState(false);
  const [generalSection, setGeneralSection] = useState<GeneralStockSubTab>('overview');
  const [inventoryExpanded, setInventoryExpanded] = useState(false);
  const [mainSection, setMainSection] = useState<InventorySubTab>('overview');
  const [sorterExpanded, setSorterExpanded] = useState(false);
  const [sorterSection, setSorterSection] = useState<SorterSubTab>('overview');
  const [expExpanded, setExpExpanded] = useState(false);
  const [expSection, setExpSection] = useState<ExpedicaoSubTab>('overview');
  const [sorterDateKeys, setSorterDateKeys] = useState<string[]>([]);
  const [sorterFilter, setSorterFilter] = useState<string>('ALL');
  const [globalFilter, setGlobalFilter] = useState<GlobalFilterState>(DEFAULT_GLOBAL_FILTER);
  const [recFilter, setRecFilter] = useState<GlobalFilterState>(DEFAULT_GLOBAL_FILTER);
  const [expFilter, setExpFilter] = useState<GlobalFilterState>(DEFAULT_GLOBAL_FILTER);
  const [isLoading, setIsLoading] = useState(false);
  const [loadingStatus, setLoadingStatus] = useState<string | null>(null);
  const [parseError, setParseError] = useState<string | null>(null);
  const [uploadNotice, setUploadNotice] = useState<string | null>(null);
  const [lastShareUrl, setLastShareUrl] = useState<string | null>(null);
  const [shareCopied, setShareCopied] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);
  const [confirmClearSorter, setConfirmClearSorter] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [filesModalOpen, setFilesModalOpen] = useState(false);
  const [pendingUploadFiles, setPendingUploadFiles] = useState<File[]>([]);
  const [pendingTargetTab, setPendingTargetTab] = useState<ModuleTab>('estoque_geral');

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (user) => {
      setCurrentUser(user);
    });
    return () => unsub();
  }, []);

  const [loadingGeneralDetailId, setLoadingGeneralDetailId] = useState<string | null>(null);
  const inFlightGeneralDetailRef = useRef<Map<string, Promise<GeneralStockFileRecord | null>>>(
    new Map()
  );
  const applyCloudPickingResultRef = useRef<(r: Awaited<ReturnType<typeof loadCloudPanelSnapshots>> | null) => void>(() => {});
  const applyCloudSorterResultRef = useRef<(r: Awaited<ReturnType<typeof loadCloudSorterSnapshots>> | null) => void>(() => {});
  const applyCloudGeneralResultRef = useRef<(r: Awaited<ReturnType<typeof loadCloudGeneralStock>> | null) => void>(() => {});
  const applyCloudSectorResultRef = useRef<(sector: 'recebimento' | 'expedicao', r: Awaited<ReturnType<typeof loadCloudPanelSnapshots>> | null) => void>(() => {});

  // Live local-state signatures used by two-way real-time onSnapshot listeners to skip echoes & prevent sync loops
  const isDemoIdFn = (id: string) => id.includes('-demo-');
  const buildExpDestinoSig = (m: ExpedicaoDestinoMappingConfig | null) =>
    m && m.rules.length > 0
      ? `${m.uploadedAtIso || ''}::${m.fileName || ''}::${m.rules.length}`
      : 'EMPTY';

  const pickingSigRef = useRef<string>('');
  pickingSigRef.current = snapshots
    .filter((s) => !isDemoIdFn(s.id))
    .map((s) => computePickingSnapshotHash(s))
    .join('|');

  const sorterSigRef = useRef<string>('');
  sorterSigRef.current = sorterSnapshots
    .filter((s) => !isDemoIdFn(s.id))
    .map((s) => computeSorterSnapshotHash(s))
    .join('|');

  const generalReportsSigRef = useRef<string>('');
  generalReportsSigRef.current = generalStockFiles
    .filter((r) => !isDemoIdFn(r.id))
    .map((r) => computeGeneralStockReportHash(r, generalStockMapping))
    .join('|');

  const deparaHashRef = useRef<string>('');
  deparaHashRef.current = generalStockMapping
    ? computeGeneralStockMappingHash(generalStockMapping)
    : '';

  const recSigRef = useRef<string>('');
  recSigRef.current = recSnapshots
    .filter((s) => !isDemoIdFn(s.id))
    .map((s) => computePickingSnapshotHash(s))
    .join('|');

  const expSigRef = useRef<string>('');
  expSigRef.current = expSnapshots
    .filter((s) => !isDemoIdFn(s.id))
    .map((s) => computePickingSnapshotHash(s))
    .join('|');

  const c1KardexSigRef = useRef<string>('');
  c1KardexSigRef.current = cloudC1KardexSig;

  const expDestinoDeParaSigRef = useRef<string>(buildExpDestinoSig(expDestinoMapping));
  expDestinoDeParaSigRef.current = buildExpDestinoSig(expDestinoMapping);

  const isSyncingPickingRef = useRef(false);
  isSyncingPickingRef.current = isSyncingCloud;
  const isSyncingSorterRef = useRef(false);
  isSyncingSorterRef.current = isSyncingSorterCloud;
  const isSyncingGeneralRef = useRef(false);
  isSyncingGeneralRef.current = isSyncingGeneralCloud;
  const isSyncingRecRef = useRef(false);
  isSyncingRecRef.current = isSyncingRecCloud;
  const isSyncingExpRef = useRef(false);
  isSyncingExpRef.current = isSyncingExpCloud;
  const isSyncingC1Ref = useRef(false);
  isSyncingC1Ref.current = isSyncingC1Kardex;

  const pickingDeletedIdsRef = useRef<string[]>([]);
  const sorterDeletedIdsRef = useRef<string[]>([]);
  const generalDeletedIdsRef = useRef<string[]>([]);
  const recDeletedIdsRef = useRef<string[]>([]);
  const expDeletedIdsRef = useRef<string[]>([]);

  // Two-way real-time Firestore listeners (active on BOTH main app and shared link)
  useEffect(() => {
    if (!bootstrapDone || isFirestoreQuotaExceeded() || quotaExceeded) return;
    const { docId: pickingDocId } = getTabDocIdForSnapshots(panelId);
    const sorterDocId = getTabDocIdForSorter(panelId);
    const generalDocId = getTabDocIdForGeneralStock(panelId);
    const recDocId = getTabDocIdForSnapshots(getSectorCloudPanelId(panelId, 'recebimento')).docId;
    const expDocId = getTabDocIdForSnapshots(getSectorCloudPanelId(panelId, 'expedicao')).docId;

    const hasRichExpedicaoRows = (s: SavedSnapshot | undefined | null): boolean =>
      Boolean(
        s?.expedicaoData &&
          typeof s.expedicaoData === 'object' &&
          typeof s.expedicaoData.packedRows === 'string' &&
          s.expedicaoData.packedRows.length > 0 &&
          s.expedicaoData.packedRows.trim() !== '-'
      );

    const mirrorSnapshotsToIdb = (
      tab: 'picking' | 'recebimento' | 'expedicao',
      list: SavedSnapshot[],
      deletedIds?: string[],
      clearedAtIso?: string
    ) => {
      void (async () => {
        if (clearedAtIso && list.length === 0) {
          await clearAllSnapshots(tab);
          return;
        }
        if (Array.isArray(deletedIds)) {
          for (const id of deletedIds) {
            if (id) await deleteSnapshotById(id, tab);
          }
        }
        const existingLocal = tab === 'expedicao' ? await loadAllSnapshots('expedicao') : [];
        const existingLocalById = new Map(existingLocal.map((s) => [sanitizeFirestoreId(s.id), s]));
        for (const item of list) {
          if (isDemoIdFn(item.id)) continue;
          if (tab === 'expedicao' && !hasRichExpedicaoRows(item)) {
            const localItem = existingLocalById.get(sanitizeFirestoreId(item.id));
            if (hasRichExpedicaoRows(localItem)) {
              continue;
            }
          }
          await saveSnapshot(item, tab);
        }
      })().catch(() => {});
    };

    const mirrorSorterToIdb = (
      list: SorterSavedSnapshot[],
      deletedIds?: string[],
      clearedAtIso?: string
    ) => {
      void (async () => {
        if (clearedAtIso && list.length === 0) {
          await clearAllSorterSnapshots();
          return;
        }
        if (Array.isArray(deletedIds)) {
          for (const id of deletedIds) {
            if (id) await deleteSorterSnapshotById(id);
          }
        }
        for (const item of list) {
          if (!isDemoIdFn(item.id)) {
            await saveSorterSnapshot(item);
          }
        }
      })().catch(() => {});
    };

    const mirrorGeneralToIdb = (
      list: GeneralStockFileRecord[],
      deletedIds?: string[],
      clearedAtIso?: string
    ) => {
      void (async () => {
        if (clearedAtIso && list.length === 0) {
          await clearAllGeneralStockFiles();
          return;
        }
        if (Array.isArray(deletedIds)) {
          for (const id of deletedIds) {
            if (id) await deleteGeneralStockFileById(id);
          }
        }
        for (const item of list) {
          if (!isDemoIdFn(item.id)) {
            await saveGeneralStockFile(item);
          }
        }
      })().catch(() => {});
    };

    const onListenError = (err: unknown) => {
      markQuotaStateIfNeeded(err);
    };

    // Skip the very first immediate snapshot per listener because bootstrap() just loaded fresh from server
    // and auto-sync may be publishing unsynced local records right now.
    let initPicking = false;
    let initC1 = false;
    let initSorter = false;
    let initGeneral = false;
    let initDePara = false;
    let initRec = false;
    let initExp = false;
    let initExpDest = false;
    let disposed = false;

    const unsubs = [
      onSnapshot(
        doc(db, 'panels', pickingDocId),
        (snap) => {
          if (!initPicking) {
            initPicking = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingPickingRef.current) return;
          const data = snap.data() as any;
          void (async () => {
            const hydrated = await hydrateSnapshotsBundleWithOverflow(pickingDocId, data, true);
            if (disposed || isSyncingPickingRef.current) return;
            if (Array.isArray(hydrated.deletedIds)) {
              pickingDeletedIdsRef.current = hydrated.deletedIds;
            }
            const incomingSig = hydrated.snapshots
              .filter((s) => !isDemoIdFn(s.id))
              .map((s) => computePickingSnapshotHash(s))
              .join('|');
            if (incomingSig === pickingSigRef.current) return;
            cacheCloudBundleRaw(pickingDocId, data);
            clearSessionReadCache();
            cloudBootstrapOkRef.current.picking = true;
            const effOwner = hydrated.ownerUid || auth.currentUser?.uid || 'panel_admin';
            lastAutoSyncKeyRef.current = `${effOwner}::${incomingSig}`;
            applyCloudPickingResultRef.current(hydrated);
            mirrorSnapshotsToIdb('picking', hydrated.snapshots, hydrated.deletedIds, hydrated.clearedAtIso);
          })().catch(() => {});
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', C1_KARDEX_DOC_ID),
        (snap) => {
          if (!initC1) {
            initC1 = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingC1Ref.current) return;
          const data = snap.data() as any;
          const incomingSig = String(data.sig || '');
          if (incomingSig && incomingSig === c1KardexSigRef.current) return;
          cacheCloudBundleRaw(C1_KARDEX_DOC_ID, data);
          cloudBootstrapOkRef.current.c1Kardex = true;
          const hydrated = hydrateC1KardexBundle(data);
          const effOwner = data.ownerUid || auth.currentUser?.uid || 'panel_admin';
          lastAutoC1SyncKeyRef.current = `${effOwner}::${incomingSig}`;
          setC1KardexFiles(hydrated);
          setCloudC1KardexSig(incomingSig);
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', sorterDocId),
        (snap) => {
          if (!initSorter) {
            initSorter = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingSorterRef.current) return;
          const data = snap.data() as any;
          void (async () => {
            const hydrated = await hydrateSorterBundleWithOverflow(sorterDocId, data, true);
            if (disposed || isSyncingSorterRef.current) return;
            if (Array.isArray(hydrated.deletedIds)) {
              sorterDeletedIdsRef.current = hydrated.deletedIds;
            }
            const incomingSig = hydrated.snapshots
              .filter((s) => !isDemoIdFn(s.id))
              .map((s) => computeSorterSnapshotHash(s))
              .join('|');
            if (incomingSig === sorterSigRef.current) return;
            cacheCloudBundleRaw(sorterDocId, data);
            clearSessionReadCache();
            cloudBootstrapOkRef.current.sorter = true;
            const effOwner = hydrated.ownerUid || auth.currentUser?.uid || 'panel_admin';
            lastAutoSorterSyncKeyRef.current = `${effOwner}::${incomingSig}`;
            applyCloudSorterResultRef.current(hydrated);
            mirrorSorterToIdb(hydrated.snapshots, hydrated.deletedIds, hydrated.clearedAtIso);
          })().catch(() => {});
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', generalDocId),
        (snap) => {
          if (!initGeneral) {
            initGeneral = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingGeneralRef.current) return;
          const data = snap.data() as any;
          void (async () => {
            const currentMap = generalStockMappingRef.current || readCachedDeParaMapping();
            const hydrated = await hydrateGeneralBundleWithOverflow(
              generalDocId,
              data,
              currentMap,
              true
            );
            if (disposed || isSyncingGeneralRef.current) return;
            if (Array.isArray(hydrated.deletedIds)) {
              generalDeletedIdsRef.current = hydrated.deletedIds;
            }
            const incomingReportsSig = hydrated.reports
              .filter((r) => !isDemoIdFn(r.id))
              .map((r) => computeGeneralStockReportHash(r, currentMap))
              .join('|');
            if (incomingReportsSig === generalReportsSigRef.current) return;
            cacheCloudBundleRaw(generalDocId, data);
            clearSessionReadCache();
            cloudBootstrapOkRef.current.general = true;
            const effOwner = hydrated.ownerUid || auth.currentUser?.uid || 'panel_admin';
            const mapHash = computeGeneralStockMappingHash(currentMap);
            lastAutoGeneralSyncKeyRef.current = `${effOwner}::${mapHash}::${incomingReportsSig}`;
            applyCloudGeneralResultRef.current(hydrated);
            mirrorGeneralToIdb(hydrated.reports, hydrated.deletedIds, hydrated.clearedAtIso);
          })().catch(() => {});
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', DEPARA_DOC_ID),
        (snap) => {
          if (!initDePara) {
            initDePara = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingGeneralRef.current) return;
          const data = snap.data() as any;
          const mapped = rehydrateDeParaDoc(data);
          const incomingMapHash = mapped ? computeGeneralStockMappingHash(mapped) : '';
          if (incomingMapHash === deparaHashRef.current) return;
          cacheCloudBundleRaw(DEPARA_DOC_ID, data);
          if (mapped) {
            setGeneralStockMapping(mapped);
            generalStockMappingRef.current = mapped;
            setGeneralCloudMappingHash(incomingMapHash);
            void saveGeneralStockMapping(mapped).catch(() => {});
            setGeneralStockFiles((prev) => {
              const next =
                prev.length > 0
                  ? prev.map((r) => reprocessGeneralStockReportWithMapping(r, mapped))
                  : prev;
              const nextHashes = new Map<string, string>();
              for (const r of next) {
                if (!isDemoIdFn(r.id)) {
                  nextHashes.set(
                    sanitizeFirestoreId(r.id),
                    computeGeneralStockReportHash(r, mapped)
                  );
                }
              }
              setGeneralCloudHashes(nextHashes);
              const nextReportsSig = next
                .filter((r) => !isDemoIdFn(r.id))
                .map((r) => computeGeneralStockReportHash(r, mapped))
                .join('|');
              const effOwner = data.ownerUid || auth.currentUser?.uid || 'panel_admin';
              lastAutoGeneralSyncKeyRef.current = `${effOwner}::${incomingMapHash}::${nextReportsSig}`;
              return next;
            });
          }
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', recDocId),
        (snap) => {
          if (!initRec) {
            initRec = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingRecRef.current) return;
          const data = snap.data() as any;
          void (async () => {
            const hydrated = await hydrateSnapshotsBundleWithOverflow(recDocId, data, true);
            if (disposed || isSyncingRecRef.current) return;
            if (Array.isArray(hydrated.deletedIds)) {
              recDeletedIdsRef.current = hydrated.deletedIds;
            }
            const normalized = normalizeRecebimentoSnapshots(hydrated.snapshots);
            const incomingSig = normalized
              .filter((s) => !isDemoIdFn(s.id))
              .map((s) => computePickingSnapshotHash(s))
              .join('|');
            if (incomingSig === recSigRef.current) return;
            cacheCloudBundleRaw(recDocId, data);
            clearSessionReadCache();
            cloudBootstrapOkRef.current.rec = true;
            const effOwner = hydrated.ownerUid || auth.currentUser?.uid || 'panel_admin';
            lastAutoRecSyncKeyRef.current = `${effOwner}::${incomingSig}`;
            applyCloudSectorResultRef.current('recebimento', hydrated);
            mirrorSnapshotsToIdb('recebimento', normalized, hydrated.deletedIds, hydrated.clearedAtIso);
          })().catch(() => {});
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', expDocId),
        (snap) => {
          if (!initExp) {
            initExp = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists() || isSyncingExpRef.current) return;
          const data = snap.data() as any;
          void (async () => {
            const hydrated = await hydrateSnapshotsBundleWithOverflow(expDocId, data, true);
            if (disposed || isSyncingExpRef.current) return;
            if (Array.isArray(hydrated.deletedIds)) {
              expDeletedIdsRef.current = hydrated.deletedIds;
            }
            const incomingSig = hydrated.snapshots
              .filter((s) => !isDemoIdFn(s.id))
              .map((s) => computePickingSnapshotHash(s))
              .join('|');
            if (incomingSig === expSigRef.current) return;
            cacheCloudBundleRaw(expDocId, data);
            clearSessionReadCache();
            cloudBootstrapOkRef.current.exp = true;
            const effOwner = hydrated.ownerUid || auth.currentUser?.uid || 'panel_admin';
            lastAutoExpSyncKeyRef.current = `${effOwner}::${incomingSig}`;
            applyCloudSectorResultRef.current('expedicao', hydrated);
            mirrorSnapshotsToIdb('expedicao', hydrated.snapshots, hydrated.deletedIds, hydrated.clearedAtIso);
          })().catch(() => {});
        },
        onListenError
      ),
      onSnapshot(
        doc(db, 'panels', EXP_DESTINOS_DEPARA_DOC_ID),
        (snap) => {
          if (!initExpDest) {
            initExpDest = true;
            return;
          }
          if (snap.metadata.hasPendingWrites || !snap.exists()) return;
          const data = snap.data() as any;
          const hydrated = rehydrateExpedicaoDestinoDeParaDoc(data);
          const incomingSig = buildExpDestinoSig(hydrated);
          if (incomingSig === expDestinoDeParaSigRef.current) return;
          expDestinoDeParaSigRef.current = incomingSig;
          cacheCloudBundleRaw(EXP_DESTINOS_DEPARA_DOC_ID, data);
          clearSessionReadCache();
          setExpDestinoMapping(hydrated);
        },
        onListenError
      ),
    ];

    return () => {
      disposed = true;
      for (const unsub of unsubs) unsub();
    };
  }, [panelId, bootstrapDone, quotaExceeded]);

  useEffect(() => {
    if (activeModuleTab === 'estoque_geral' && generalStockFiles.length === 0) {
      void (async () => {
        try {
          const [cloudRes, localFiles, cachedGen, localMap] = await Promise.all([
            loadCloudGeneralStock(panelId, true).catch(() => null),
            isSharedLinkMode ? Promise.resolve([] as GeneralStockFileRecord[]) : loadAllGeneralStockFiles().catch(() => []),
            Promise.resolve(readCachedCloudGeneralStock(panelId)),
            isSharedLinkMode ? Promise.resolve(null) : loadGeneralStockMapping().catch(() => null),
          ]);
          const map = cloudRes?.mapping || localMap || generalStockMapping || readCachedDeParaMapping();
          if (map && !generalStockMapping) {
            setGeneralStockMapping(map);
            generalStockMappingRef.current = map;
          }
          const allReps =
            isSharedLinkMode && cloudRes?.exists
              ? cloudRes.reports || []
              : [
                  ...(cloudRes?.reports || []),
                  ...(cachedGen?.reports || []),
                  ...localFiles,
                ];
          const deduped = deduplicateGeneralStockFilesByReportDate(allReps);
          if (deduped.length > 0) {
            const reprocessed = map && map.rules.length > 0
              ? deduped.map((r) => reprocessGeneralStockReportWithMapping(r, map))
              : deduped;
            setGeneralStockFiles(reprocessed);
            const latest = reprocessed[reprocessed.length - 1];
            if (latest) setActiveGeneralStockId(latest.id);

            const pulledKardex: C1KardexFileRecord[] = [];
            for (const gr of reprocessed) {
              if (!gr || isDemoId(gr.id)) continue;
              const sh = gr.workbook?.sheets[gr.selectedSheetIndex ?? 0] || gr.workbook?.sheets[0];
              const c1Idx = gr.c1HistoryIndex || extractC1HistoryIndexFromSheet(sh);
              if (
                c1Idx &&
                (Object.keys(c1Idx.byPlt).length > 0 || Object.keys(c1Idx.byIlpn).length > 0)
              ) {
                const reportDateIso = getGeneralStockReportDateKey(gr);
                pulledKardex.push({
                  id: `estoque_geral__${reportDateIso}`,
                  source: 'estoque_geral',
                  reportDateIso,
                  reportDateLabel: formatIsoDatePtBr(reportDateIso) || reportDateIso,
                  fileName: gr.workbook?.fileName || gr.label || `estoque_geral__${reportDateIso}`,
                  uploadedAtIso: gr.uploadedAtIso || new Date().toISOString(),
                  byPlt: c1Idx.byPlt,
                  byIlpn: c1Idx.byIlpn,
                });
              }
            }
            if (pulledKardex.length > 0) {
              setC1KardexFiles((prev) => {
                const kMap = new Map(prev.map((x) => [x.id, x]));
                for (const rec of pulledKardex) {
                  const prevRec = kMap.get(rec.id);
                  const prevCount = prevRec
                    ? Object.keys(prevRec.byPlt || {}).length + Object.keys(prevRec.byIlpn || {}).length
                    : 0;
                  const nextCount =
                    Object.keys(rec.byPlt || {}).length + Object.keys(rec.byIlpn || {}).length;
                  if (nextCount > prevCount) {
                    kMap.set(rec.id, rec);
                    if (!isSharedLinkMode) void saveC1KardexFile(rec);
                  }
                }
                return Array.from(kMap.values()).sort((a, b) => {
                  const d = b.reportDateIso.localeCompare(a.reportDateIso);
                  if (d !== 0) return d;
                  return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
                });
              });
            }
          }
        } catch (e) {
          console.warn('Erro ao auto-puxar estoque geral:', e);
        }
      })();
    }
  }, [activeModuleTab, generalStockFiles.length, panelId, generalStockMapping]);

  const applyCloudPickingResult = (
    cloudResult: Awaited<ReturnType<typeof loadCloudPanelSnapshots>> | null
  ) => {
    const syncedHashes = new Map<string, string>();
    const list = deduplicateSnapshotsByReportDate(cloudResult?.snapshots || []);
    for (const cs of list) {
      syncedHashes.set(sanitizeFirestoreId(cs.id), computePickingSnapshotHash(cs));
    }
    setCloudSnapshotHashes(syncedHashes);
    setHasCloudPanel(Boolean(cloudResult?.exists && syncedHashes.size > 0));
    if (cloudResult?.ownerUid) {
      setCloudPanelOwnerUid(cloudResult.ownerUid);
    }
    setSnapshots(list);
    if (list.length > 0) {
      const latest = list[list.length - 1];
      const baseline = findBaselineSnapshot(list) || list[0];
      if (latest && baseline) {
        // Referência principal sempre ancorada no arquivo de data mais recente disponível
        setActiveSnapshotId(latest.id);
        setBeforeSnapshotId(baseline.id);
        setAfterSnapshotId(latest.id);
      }
    } else {
      setActiveSnapshotId('');
      setBeforeSnapshotId('');
      setAfterSnapshotId('');
    }
  };

  const applyCloudSorterResult = (
    sorterCloudResult: Awaited<ReturnType<typeof loadCloudSorterSnapshots>> | null
  ) => {
    const syncedHashes = new Map<string, string>();
    const list = sorterCloudResult?.snapshots || [];
    for (const cs of list) {
      syncedHashes.set(sanitizeFirestoreId(cs.id), computeSorterSnapshotHash(cs));
    }
    setSorterCloudHashes(syncedHashes);
    setHasSorterCloudPanel(Boolean(sorterCloudResult?.exists && syncedHashes.size > 0));
    if (sorterCloudResult?.ownerUid) {
      setSorterCloudOwnerUid(sorterCloudResult.ownerUid);
    }
    setSorterSnapshots(list);
    const latest = list[list.length - 1];
    if (latest) {
      setActiveSorterId(latest.id);
    } else {
      setActiveSorterId('');
    }
  };

  const resolvePreferredGeneralMapping = (
    localMap: GeneralStockMappingConfig | null,
    cloudMap: GeneralStockMappingConfig | null,
    preferCloud = false
  ): GeneralStockMappingConfig | null => {
    const validLocal = localMap && localMap.rules.length > 0 ? localMap : null;
    const validCloud = cloudMap && cloudMap.rules.length > 0 ? cloudMap : null;
    if (preferCloud) {
      return validCloud || validLocal;
    }
    if (validCloud && !validLocal) return validCloud;
    if (validLocal && !validCloud) return validLocal;
    if (validCloud && validLocal) {
      const localTs = validLocal.uploadedAtIso || '';
      const cloudTs = validCloud.uploadedAtIso || '';
      if (cloudTs > localTs) return validCloud;
      if (cloudTs === localTs && validCloud.rules.length > validLocal.rules.length) {
        return validCloud;
      }
      return validLocal;
    }
    return null;
  };

  const applyCloudGeneralResult = (
    generalCloudResult: Awaited<ReturnType<typeof loadCloudGeneralStock>> | null
  ) => {
    const syncedHashes = new Map<string, string>();
    const cloudReports = generalCloudResult?.reports || [];
    const list = generalCloudResult?.exists
      ? deduplicateGeneralStockFilesByReportDate(cloudReports)
      : generalStockFiles;

    const cloudMapping =
      generalCloudResult?.mapping && generalCloudResult.mapping.rules.length > 0
        ? generalCloudResult.mapping
        : null;
    const effectiveMapping = resolvePreferredGeneralMapping(
      generalStockMappingRef.current,
      cloudMapping,
      true
    );
    for (const r of list) {
      syncedHashes.set(
        sanitizeFirestoreId(r.id),
        computeGeneralStockReportHash(r, effectiveMapping)
      );
    }
    setGeneralCloudHashes(syncedHashes);
    setGeneralCloudMappingHash(
      effectiveMapping ? computeGeneralStockMappingHash(effectiveMapping) : ''
    );
    setHasGeneralCloudPanel(
      Boolean((generalCloudResult?.exists || list.length > 0) && (syncedHashes.size > 0 || effectiveMapping !== null))
    );
    if (generalCloudResult?.ownerUid) {
      setGeneralCloudOwnerUid(generalCloudResult.ownerUid);
    }
    generalStockMappingRef.current = effectiveMapping;
    setGeneralStockMapping(effectiveMapping);
    if (effectiveMapping && effectiveMapping === cloudMapping) {
      void saveGeneralStockMapping(effectiveMapping).catch(() => {});
    }
    const resolvedList =
      effectiveMapping && effectiveMapping.rules.length > 0
        ? list.map((r) => reprocessGeneralStockReportWithMapping(r, effectiveMapping))
        : list;
    setGeneralStockFiles((prev) => {
      const prevById = new Map(prev.map((item) => [item.id, item]));
      return resolvedList.map((r) => {
        const existing = prevById.get(r.id);
        const sameSig =
          existing &&
          existing.cloudDetailMeta?.sig &&
          r.cloudDetailMeta?.sig &&
          existing.cloudDetailMeta.sig === r.cloudDetailMeta.sig;
        if (sameSig && existing.pltIlpnPacked && !r.pltIlpnPacked) {
          const merged = {
            ...r,
            cloudBuckets: existing.cloudBuckets || r.cloudBuckets,
            pltIlpnPacked: existing.pltIlpnPacked,
          };
          return effectiveMapping && effectiveMapping.rules.length > 0
            ? reprocessGeneralStockReportWithMapping(merged, effectiveMapping)
            : merged;
        }
        return r;
      });
    });
    const latest = resolvedList[resolvedList.length - 1];
    if (latest) {
      setActiveGeneralStockId(latest.id);
    } else {
      setActiveGeneralStockId('');
    }
  };

  const applyCloudSectorResult = (
    sector: 'recebimento' | 'expedicao',
    cloudResult: Awaited<ReturnType<typeof loadCloudPanelSnapshots>> | null
  ) => {
    const syncedHashes = new Map<string, string>();
    const rawList = cloudResult?.snapshots || [];
    const list =
      sector === 'recebimento' ? normalizeRecebimentoSnapshots(rawList) : rawList;
    for (const cs of list) {
      syncedHashes.set(sanitizeFirestoreId(cs.id), computePickingSnapshotHash(cs));
    }
    const latest = list[list.length - 1];
    const baseline = list.length > 0 ? findBaselineSnapshot(list) || list[0] : null;

    if (sector === 'recebimento') {
      setRecCloudHashes(syncedHashes);
      setHasRecCloudPanel(Boolean(cloudResult?.exists && syncedHashes.size > 0));
      if (cloudResult?.ownerUid) setRecCloudOwnerUid(cloudResult.ownerUid);
      setRecSnapshots(list);
      if (latest && baseline) {
        setRecActiveId(latest.id);
        setRecBeforeId((prev) => (list.some((s) => s.id === prev) ? prev : baseline.id));
        setRecAfterId(latest.id);
      } else {
        setRecActiveId('');
        setRecBeforeId('');
        setRecAfterId('');
      }
    } else {
      setExpCloudHashes(syncedHashes);
      setHasExpCloudPanel(Boolean(cloudResult?.exists && syncedHashes.size > 0));
      if (cloudResult?.ownerUid) setExpCloudOwnerUid(cloudResult.ownerUid);
      setExpSnapshots((prev) => {
        const prevById = new Map(prev.map((s) => [sanitizeFirestoreId(s.id), s]));
        return list.map((incoming) => {
          const inHasRows = Boolean(
            incoming.expedicaoData &&
              typeof incoming.expedicaoData === 'object' &&
              typeof incoming.expedicaoData.packedRows === 'string' &&
              incoming.expedicaoData.packedRows.length > 0 &&
              incoming.expedicaoData.packedRows.trim() !== '-'
          );
          if (inHasRows) return incoming;
          const existing = prevById.get(sanitizeFirestoreId(incoming.id));
          const exHasRows = Boolean(
            existing?.expedicaoData &&
              typeof existing.expedicaoData === 'object' &&
              typeof existing.expedicaoData.packedRows === 'string' &&
              existing.expedicaoData.packedRows.length > 0 &&
              existing.expedicaoData.packedRows.trim() !== '-'
          );
          if (existing && exHasRows) {
            return { ...incoming, expedicaoData: existing.expedicaoData };
          }
          return incoming;
        });
      });
      if (latest && baseline) {
        setExpActiveId(latest.id);
        setExpBeforeId((prev) => (list.some((s) => s.id === prev) ? prev : baseline.id));
        setExpAfterId(latest.id);
      } else {
        setExpActiveId('');
        setExpBeforeId('');
        setExpAfterId('');
      }
    }
  };

  applyCloudPickingResultRef.current = applyCloudPickingResult;
  applyCloudSorterResultRef.current = applyCloudSorterResult;
  applyCloudGeneralResultRef.current = applyCloudGeneralResult;
  applyCloudSectorResultRef.current = applyCloudSectorResult;

  const ensureGeneralReportDetail = async (
    report: GeneralStockFileRecord
  ): Promise<GeneralStockFileRecord | null> => {
    if (!report || !report.cloudDetailMeta || report.cloudDetailMeta.chunkCount <= 0) {
      return report || null;
    }
    const hasRaw = Boolean(
      report.workbook?.sheets?.[report.selectedSheetIndex ?? 0]?.rows?.length
    );
    const firstLine = report.pltIlpnPacked
      ? report.pltIlpnPacked.slice(
          0,
          report.pltIlpnPacked.indexOf('\n') >= 0
            ? report.pltIlpnPacked.indexOf('\n')
            : undefined
        )
      : '';
    if (hasRaw || firstLine.split('\t').length >= 10) {
      return report;
    }

    const reqKey = `${report.id}::${report.cloudDetailMeta.sig}`;
    const inFlight = inFlightGeneralDetailRef.current.get(reqKey);
    if (inFlight) return inFlight;

    const promise = (async (): Promise<GeneralStockFileRecord | null> => {
      setLoadingGeneralDetailId(report.id);
      try {
        const detail = await loadCloudGeneralStockReportDetail(report, panelId);
        if (!detail) return report;
        const activeMap = generalStockMappingRef.current;
        const merged: GeneralStockFileRecord = {
          ...report,
          cloudBuckets: detail.buckets,
          ...(detail.pltIlpnPacked ? { pltIlpnPacked: detail.pltIlpnPacked } : {}),
        };
        const hydrated =
          activeMap && activeMap.rules.length > 0
            ? reprocessGeneralStockReportWithMapping(merged, activeMap)
            : merged;
        setGeneralStockFiles((prev) =>
          prev.map((item) => (item.id === report.id ? hydrated : item))
        );
        return hydrated;
      } finally {
        inFlightGeneralDetailRef.current.delete(reqKey);
        setLoadingGeneralDetailId((prev) => (prev === report.id ? null : prev));
      }
    })();

    inFlightGeneralDetailRef.current.set(reqKey, promise);
    return promise;
  };

  // Carrega IndexedDB local + 6 documentos consolidados simultaneamente na nuvem via Promise.all
  useEffect(() => {
    let cancelled = false;

    async function bootstrap() {
      const handleBootstrapErr = (label: string) => (err: unknown) => {
        if (!markQuotaStateIfNeeded(err)) {
          console.warn(`Não foi possível ler painel ${label} na nuvem:`, err);
        }
        return null;
      };

      const [
        localLoaded,
        localSorterLoaded,
        localGeneralLoaded,
        localGeneralMapping,
        localRecLoaded,
        localExpLoaded,
        localC1KardexLoaded,
        generalCloudResult,
        cloudResult,
        c1KardexCloudResult,
        sorterCloudResult,
        recCloudResult,
        expCloudResult,
        deparaResult,
        expDestinosDeParaResult,
      ] = await Promise.all([
        isSharedLinkMode ? Promise.resolve([] as SavedSnapshot[]) : loadAllSnapshots('picking'),
        isSharedLinkMode ? Promise.resolve([] as SorterSavedSnapshot[]) : loadAllSorterSnapshots(),
        isSharedLinkMode
          ? Promise.resolve([] as GeneralStockFileRecord[])
          : loadAllGeneralStockFiles(),
        isSharedLinkMode ? Promise.resolve(null) : loadGeneralStockMapping(),
        isSharedLinkMode ? Promise.resolve([] as SavedSnapshot[]) : loadAllSnapshots('recebimento'),
        isSharedLinkMode ? Promise.resolve([] as SavedSnapshot[]) : loadAllSnapshots('expedicao'),
        isSharedLinkMode ? Promise.resolve([] as C1KardexFileRecord[]) : loadAllC1KardexFiles(),
        loadCloudGeneralStock('estoque_geral', true).catch(handleBootstrapErr('Estoque Geral')),
        loadCloudPanelSnapshots('picking', true).catch(handleBootstrapErr('Picking')),
        loadCloudC1Kardex(true).catch(handleBootstrapErr('Kardex C1-')),
        loadCloudSorterSnapshots('sorter', true).catch(handleBootstrapErr('Sorter')),
        loadCloudPanelSnapshots('recebimento', true).catch(handleBootstrapErr('Recebimento')),
        loadCloudPanelSnapshots('expedicao', true).catch(handleBootstrapErr('Expedição')),
        loadCloudDeParaMapping(true).catch(handleBootstrapErr('DePara')),
        loadCloudExpedicaoDestinoMapping(true).catch(handleBootstrapErr('DePara Destinos')),
      ]);

      if (cancelled) return;

      // Monta e reconstrói automaticamente no IndexedDB local o índice C1- de todos os arquivos já carregados
      if (!isSharedLinkMode) {
        const kardexById = new Map<string, C1KardexFileRecord>();
        for (const kRec of localC1KardexLoaded) {
          if (kRec && kRec.id) kardexById.set(kRec.id, kRec);
        }

        const newlyIndexed: C1KardexFileRecord[] = [];

        for (const gr of localGeneralLoaded) {
          if (!gr || isDemoId(gr.id)) continue;
          const reportDateIso = getGeneralStockReportDateKey(gr);
          const kId = `estoque_geral__${reportDateIso}`;
          const existing = kardexById.get(kId);
          const existingCount = existing
            ? Object.keys(existing.byPlt || {}).length + Object.keys(existing.byIlpn || {}).length
            : 0;

          const sh = gr.workbook?.sheets[gr.selectedSheetIndex ?? 0] || gr.workbook?.sheets[0];
          const extractedFromSheet =
            sh && ((sh.rows && sh.rows.length > 0) || sh.c1HistoryIndex)
              ? extractC1HistoryIndexFromSheet(sh)
              : undefined;
          const c1Idx = extractedFromSheet || gr.c1HistoryIndex;
          const nextCount = c1Idx
            ? Object.keys(c1Idx.byPlt).length + Object.keys(c1Idx.byIlpn).length
            : 0;

          if (c1Idx && nextCount > existingCount) {
            const kRec: C1KardexFileRecord = {
              id: kId,
              source: 'estoque_geral',
              reportDateIso,
              reportDateLabel: formatIsoDatePtBr(reportDateIso) || reportDateIso,
              fileName: gr.workbook?.fileName || gr.label || kId,
              uploadedAtIso: gr.uploadedAtIso || new Date().toISOString(),
              byPlt: c1Idx.byPlt,
              byIlpn: c1Idx.byIlpn,
            };
            kardexById.set(kId, kRec);
            newlyIndexed.push(kRec);
          }
        }

        for (const ps of localLoaded) {
          if (!ps || isDemoId(ps.id)) continue;
          const reportDateIso = getSnapshotReportDateKey(ps);
          const kId = `picking__${reportDateIso}`;
          const existing = kardexById.get(kId);
          const existingCount = existing
            ? Object.keys(existing.byPlt || {}).length + Object.keys(existing.byIlpn || {}).length
            : 0;

          const sh = ps.workbook?.sheets[ps.selectedSheetIndex ?? 0] || ps.workbook?.sheets[0];
          const extractedFromSheet =
            sh && ((sh.rows && sh.rows.length > 0) || sh.c1HistoryIndex)
              ? extractC1HistoryIndexFromSheet(sh)
              : undefined;
          const c1Idx = extractedFromSheet || ps.c1HistoryIndex;
          const nextCount = c1Idx
            ? Object.keys(c1Idx.byPlt).length + Object.keys(c1Idx.byIlpn).length
            : 0;

          if (c1Idx && nextCount > existingCount) {
            const kRec: C1KardexFileRecord = {
              id: kId,
              source: 'picking',
              reportDateIso,
              reportDateLabel: formatIsoDatePtBr(reportDateIso) || reportDateIso,
              fileName: ps.workbook?.fileName || ps.label || kId,
              uploadedAtIso: ps.extractedAtIso || new Date().toISOString(),
              byPlt: c1Idx.byPlt,
              byIlpn: c1Idx.byIlpn,
            };
            kardexById.set(kId, kRec);
            newlyIndexed.push(kRec);
          }
        }

        const sortedKardex = Array.from(kardexById.values()).sort((a, b) => {
          const d = b.reportDateIso.localeCompare(a.reportDateIso);
          if (d !== 0) return d;
          return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
        });
        if (sortedKardex.length === 0 && c1KardexCloudResult?.files?.length) {
          setC1KardexFiles(c1KardexCloudResult.files);
        } else {
          setC1KardexFiles(sortedKardex);
        }
        setCloudC1KardexSig(c1KardexCloudResult?.sig || '');

        if (newlyIndexed.length > 0) {
          for (const recToSave of newlyIndexed) {
            void saveC1KardexFile(recToSave);
          }
        }
      } else {
        setC1KardexFiles(c1KardexCloudResult?.files || initialCache.c1Kardex.files || []);
        setCloudC1KardexSig(c1KardexCloudResult?.sig || '');
      }

      if (deparaResult) {
        setGeneralStockMapping(deparaResult);
        generalStockMappingRef.current = deparaResult;
      }
      if (expDestinosDeParaResult !== undefined) {
        setExpDestinoMapping(expDestinosDeParaResult);
      }

      cloudBootstrapOkRef.current = {
        picking: cloudResult !== null,
        sorter: sorterCloudResult !== null,
        general: generalCloudResult !== null,
        rec: recCloudResult !== null,
        exp: expCloudResult !== null,
        c1Kardex: c1KardexCloudResult !== null,
      };

      // PICKING merge (indexado por Data do Relatório)
      const mergedMap = new Map<string, SavedSnapshot>();
      const syncedHashes = new Map<string, string>();
      const isPickingCloudPackedV4 =
        cloudResult?.formatVersion === SNAPSHOT_BUNDLE_FORMAT_VERSION;
      const pickingDeletedSet = new Set(cloudResult?.deletedIds || []);
      const pickingClearedAt = cloudResult?.clearedAtIso || '';
      pickingDeletedIdsRef.current = Array.from(pickingDeletedSet);

      if (cloudResult?.snapshots) {
        for (const cs of cloudResult.snapshots) {
          const sid = sanitizeFirestoreId(cs.id);
          mergedMap.set(sid, cs);
          if (!cloudResult.recoveredFromLegacy && (isPickingCloudPackedV4 || isSharedLinkMode)) {
            syncedHashes.set(sid, computePickingSnapshotHash(cs));
          }
        }
      }

      if (!isSharedLinkMode) {
        for (const ls of localLoaded) {
          const sid = sanitizeFirestoreId(ls.id);
          const localTs = ls.extractedAtIso || '';
          if (pickingDeletedSet.has(sid) || (pickingClearedAt && localTs && localTs < pickingClearedAt)) {
            void deleteSnapshotById(ls.id, 'picking').catch(() => {});
            continue;
          }
          const existingCloud = mergedMap.get(sid);
          if (existingCloud) {
            const cloudTs = existingCloud.extractedAtIso || '';
            if (localTs >= cloudTs) {
              mergedMap.set(sid, ls);
            }
          } else {
            mergedMap.set(sid, ls);
          }
        }
      }

      const merged = deduplicateSnapshotsByReportDate(Array.from(mergedMap.values()));

      setCloudSnapshotHashes(syncedHashes);
      setHasCloudPanel(Boolean(cloudResult?.exists && syncedHashes.size > 0));
      setCloudPanelOwnerUid(cloudResult?.ownerUid || null);
      setSnapshots(merged);

      if (merged.length > 0) {
        const latest = merged[merged.length - 1];
        const baseline = findBaselineSnapshot(merged) || merged[0];
        if (latest && baseline) {
          setActiveSnapshotId(latest.id);
          setBeforeSnapshotId(baseline.id);
          setAfterSnapshotId(latest.id);
        }
      }

      // SORTER merge
      const mergedSorterMap = new Map<string, SorterSavedSnapshot>();
      const syncedSorterHashes = new Map<string, string>();
      const isSorterCloudCurrent =
        sorterCloudResult?.formatVersion === SORTER_BUNDLE_FORMAT_VERSION;
      const sorterDeletedSet = new Set(sorterCloudResult?.deletedIds || []);
      const sorterClearedAt = sorterCloudResult?.clearedAtIso || '';
      sorterDeletedIdsRef.current = Array.from(sorterDeletedSet);

      if (sorterCloudResult?.snapshots) {
        for (const cs of sorterCloudResult.snapshots) {
          const sid = sanitizeFirestoreId(cs.id);
          mergedSorterMap.set(sid, cs);
          if (isSorterCloudCurrent || isSharedLinkMode) {
            syncedSorterHashes.set(sid, computeSorterSnapshotHash(cs));
          }
        }
      }

      if (!isSharedLinkMode) {
        for (const ls of localSorterLoaded) {
          let migrated = ls;
          if (
            !ls.isCloudCompact &&
            !ls.criteria.manualDateCol &&
            (ls.criteria.dateColLetter === '' || ls.criteria.dateColLetter === 'S')
          ) {
            const sh =
              ls.workbook.sheets[ls.selectedSheetIndex] || ls.workbook.sheets[0];
            if (sh && sh.colCount >= 10) {
              const nextCriteria: SorterCriteriaConfig = {
                ...ls.criteria,
                dateColLetter: 'J',
              };
              const ext = extractSorterRawRows(sh, nextCriteria);
              migrated = {
                ...ls,
                criteria: nextCriteria,
                maxFileTimestampMs: ext.maxFileTimestampMs,
              };
              void saveSorterSnapshot(migrated);
            }
          }
          const sid = sanitizeFirestoreId(migrated.id);
          const localTs = migrated.extractedAtIso || '';
          if (sorterDeletedSet.has(sid) || (sorterClearedAt && localTs && localTs < sorterClearedAt)) {
            void deleteSorterSnapshotById(migrated.id).catch(() => {});
            continue;
          }
          const existingCloud = mergedSorterMap.get(sid);
          if (existingCloud) {
            if (localTs >= (existingCloud.extractedAtIso || '')) {
              mergedSorterMap.set(sid, migrated);
            }
          } else {
            mergedSorterMap.set(sid, migrated);
          }
        }
      }

      const mergedSorter = deduplicateSorterSnapshotsByReportDate(
        Array.from(mergedSorterMap.values())
      );

      setSorterCloudHashes(syncedSorterHashes);
      setHasSorterCloudPanel(
        Boolean(sorterCloudResult?.exists && syncedSorterHashes.size > 0)
      );
      setSorterCloudOwnerUid(sorterCloudResult?.ownerUid || null);
      setSorterSnapshots(mergedSorter);

      const latestS = mergedSorter[mergedSorter.length - 1];
      if (latestS) {
        setActiveSorterId(latestS.id);
      }

      // ESTOQUE GERAL merge
      const cloudGeneralMapping =
        generalCloudResult?.mapping && generalCloudResult.mapping.rules.length > 0
          ? generalCloudResult.mapping
          : null;
      const validLocalGeneralMapping =
        localGeneralMapping && localGeneralMapping.rules.length > 0
          ? localGeneralMapping
          : null;
      const effectiveGeneralMapping = resolvePreferredGeneralMapping(
        validLocalGeneralMapping,
        cloudGeneralMapping,
        isSharedLinkMode
      );

      if (
        !isSharedLinkMode &&
        effectiveGeneralMapping &&
        effectiveGeneralMapping === cloudGeneralMapping
      ) {
        void saveGeneralStockMapping(effectiveGeneralMapping);
      }

      const mergedGeneralMap = new Map<string, GeneralStockFileRecord>();
      const syncedGeneralHashes = new Map<string, string>();
      const isGeneralCloudCurrent =
        generalCloudResult?.formatVersion === GENERAL_STOCK_BUNDLE_FORMAT_VERSION;
      const generalDeletedSet = new Set(generalCloudResult?.deletedIds || []);
      const generalClearedAt = generalCloudResult?.clearedAtIso || '';
      generalDeletedIdsRef.current = Array.from(generalDeletedSet);

      // 1) Populate from ACTUAL Firestore reports (only these count toward syncedGeneralHashes!)
      for (const cr of generalCloudResult?.reports || []) {
        if (!cr || !cr.id) continue;
        const rid = sanitizeFirestoreId(cr.id);
        mergedGeneralMap.set(rid, cr);
        if (isGeneralCloudCurrent || isSharedLinkMode) {
          syncedGeneralHashes.set(
            rid,
            computeGeneralStockReportHash(cr, cloudGeneralMapping)
          );
        }
      }

      // 2) Merge localStorage cache ONLY on main app for reports not deleted (never mark them as synced!)
      if (!isSharedLinkMode) {
        const cachedGenReports = initialCache.general?.reports || [];
        const cachedCacheReports = readCachedCloudGeneralStock(panelId)?.reports || [];
        for (const cr of [...cachedGenReports, ...cachedCacheReports]) {
          if (!cr || !cr.id) continue;
          const rid = sanitizeFirestoreId(cr.id);
          const ts = cr.uploadedAtIso || '';
          if (generalDeletedSet.has(rid) || (generalClearedAt && ts && ts < generalClearedAt)) {
            continue;
          }
          if (!mergedGeneralMap.has(rid)) {
            mergedGeneralMap.set(rid, cr);
          }
        }
      }

      // 3) Merge IndexedDB reports (keep all non-deleted local files so unsynced files auto-publish to Firestore!)
      for (const lr of localGeneralLoaded) {
        if (lr && lr.id) {
          const rid = sanitizeFirestoreId(lr.id);
          const localTs = lr.uploadedAtIso || '';
          if (generalDeletedSet.has(rid) || (generalClearedAt && localTs && localTs < generalClearedAt)) {
            void deleteGeneralStockFileById(lr.id).catch(() => {});
            continue;
          }
          // Auto-compact legacy multi-hundred-MB raw Excel reports in IndexedDB (C1- Kardex already extracted above)
          const hasRaw = Boolean(
            lr.workbook?.sheets?.some((s) => s && Array.isArray(s.rows) && s.rows.length > 0)
          );
          const compactLr = hasRaw
            ? compactGeneralStockFileRecord(lr, effectiveGeneralMapping)
            : lr;
          if (hasRaw && !isSharedLinkMode && !isDemoId(compactLr.id)) {
            void saveGeneralStockFile(compactLr);
          }
          const existingCloud = mergedGeneralMap.get(rid);
          if (existingCloud) {
            if (localTs >= (existingCloud.uploadedAtIso || '')) {
              mergedGeneralMap.set(rid, compactLr);
            }
          } else {
            mergedGeneralMap.set(rid, compactLr);
          }
        }
      }

      const dedupedGeneral = deduplicateGeneralStockFilesByReportDate(
        Array.from(mergedGeneralMap.values())
      );
      const mergedGeneral =
        effectiveGeneralMapping && effectiveGeneralMapping.rules.length > 0
          ? dedupedGeneral.map((r) =>
              reprocessGeneralStockReportWithMapping(r, effectiveGeneralMapping)
            )
          : dedupedGeneral;

      setGeneralCloudHashes(syncedGeneralHashes);
      setGeneralCloudMappingHash(
        cloudGeneralMapping ? computeGeneralStockMappingHash(cloudGeneralMapping) : ''
      );
      setHasGeneralCloudPanel(
        Boolean(
          (generalCloudResult?.exists || dedupedGeneral.length > 0) &&
            (syncedGeneralHashes.size > 0 || cloudGeneralMapping !== null || dedupedGeneral.length > 0)
        )
      );
      setGeneralCloudOwnerUid(generalCloudResult?.ownerUid || null);
      generalStockMappingRef.current = effectiveGeneralMapping;
      setGeneralStockMapping(effectiveGeneralMapping);
      setGeneralStockFiles(mergedGeneral);
      const latestGeneral = mergedGeneral[mergedGeneral.length - 1];
      if (latestGeneral) {
        setActiveGeneralStockId(latestGeneral.id);
      }

      // RECEBIMENTO merge
      const mergedRecMap = new Map<string, SavedSnapshot>();
      const syncedRecHashes = new Map<string, string>();
      const isRecCloudPackedV4 =
        recCloudResult?.formatVersion === SNAPSHOT_BUNDLE_FORMAT_VERSION;
      const recDeletedSet = new Set(recCloudResult?.deletedIds || []);
      const recClearedAt = recCloudResult?.clearedAtIso || '';
      recDeletedIdsRef.current = Array.from(recDeletedSet);
      if (recCloudResult?.snapshots) {
        for (const cs of recCloudResult.snapshots) {
          const sid = sanitizeFirestoreId(cs.id);
          mergedRecMap.set(sid, cs);
          if (isRecCloudPackedV4 || isSharedLinkMode) {
            syncedRecHashes.set(sid, computePickingSnapshotHash(cs));
          }
        }
      }
      if (!isSharedLinkMode) {
        for (const ls of localRecLoaded) {
          const sid = sanitizeFirestoreId(ls.id);
          const localTs = ls.extractedAtIso || '';
          if (recDeletedSet.has(sid) || (recClearedAt && localTs && localTs < recClearedAt)) {
            void deleteSnapshotById(ls.id, 'recebimento').catch(() => {});
            continue;
          }
          const existingCloud = mergedRecMap.get(sid);
          if (existingCloud) {
            if (localTs >= (existingCloud.extractedAtIso || '')) {
              mergedRecMap.set(sid, ls);
            }
          } else {
            mergedRecMap.set(sid, ls);
          }
        }
      }
      const mergedRec = deduplicateSnapshotsByReportDate(
        normalizeRecebimentoSnapshots(Array.from(mergedRecMap.values()))
      );
      setRecCloudHashes(syncedRecHashes);
      setHasRecCloudPanel(Boolean(recCloudResult?.exists && syncedRecHashes.size > 0));
      setRecCloudOwnerUid(recCloudResult?.ownerUid || null);
      setRecSnapshots(mergedRec);
      if (mergedRec.length > 0) {
        const latestR = mergedRec[mergedRec.length - 1];
        const baselineR = findBaselineSnapshot(mergedRec) || mergedRec[0];
        if (latestR && baselineR) {
          setRecActiveId(latestR.id);
          setRecBeforeId(baselineR.id);
          setRecAfterId(latestR.id);
        }
      }

      // EXPEDIÇÃO merge
      const mergedExpMap = new Map<string, SavedSnapshot>();
      const syncedExpHashes = new Map<string, string>();
      const isExpCloudPackedV4 =
        expCloudResult?.formatVersion === SNAPSHOT_BUNDLE_FORMAT_VERSION;
      const expDeletedSet = new Set(expCloudResult?.deletedIds || []);
      const expClearedAt = expCloudResult?.clearedAtIso || '';
      expDeletedIdsRef.current = Array.from(expDeletedSet);
      if (expCloudResult?.snapshots) {
        for (const cs of expCloudResult.snapshots) {
          const sid = sanitizeFirestoreId(cs.id);
          mergedExpMap.set(sid, cs);
          if (isExpCloudPackedV4 || isSharedLinkMode) {
            syncedExpHashes.set(sid, computePickingSnapshotHash(cs));
          }
        }
      }
      if (!isSharedLinkMode) {
        const hasValidExpRows = (s: SavedSnapshot | undefined): boolean =>
          Boolean(
            s?.expedicaoData &&
              typeof s.expedicaoData === 'object' &&
              typeof s.expedicaoData.packedRows === 'string' &&
              s.expedicaoData.packedRows.length > 0 &&
              s.expedicaoData.packedRows.trim() !== '-'
          );
        for (const ls of localExpLoaded) {
          const sid = sanitizeFirestoreId(ls.id);
          const localTs = ls.extractedAtIso || '';
          if (expDeletedSet.has(sid) || (expClearedAt && localTs && localTs < expClearedAt)) {
            void deleteSnapshotById(ls.id, 'expedicao').catch(() => {});
            continue;
          }
          const existingCloud = mergedExpMap.get(sid);
          if (existingCloud) {
            const localHasRows = hasValidExpRows(ls);
            const cloudHasRows = hasValidExpRows(existingCloud);
            if ((localHasRows && !cloudHasRows) || localTs >= (existingCloud.extractedAtIso || '')) {
              mergedExpMap.set(sid, ls);
              if (localHasRows && !cloudHasRows) {
                syncedExpHashes.delete(sid);
              }
            }
          } else {
            mergedExpMap.set(sid, ls);
          }
        }
      }
      const mergedExp = deduplicateSnapshotsByReportDate(Array.from(mergedExpMap.values()));
      setExpCloudHashes(syncedExpHashes);
      setHasExpCloudPanel(Boolean(expCloudResult?.exists && syncedExpHashes.size > 0));
      setExpCloudOwnerUid(expCloudResult?.ownerUid || null);
      setExpSnapshots(mergedExp);
      if (mergedExp.length > 0) {
        const latestE = mergedExp[mergedExp.length - 1];
        const baselineE = findBaselineSnapshot(mergedExp) || mergedExp[0];
        if (latestE && baselineE) {
          setExpActiveId(latestE.id);
          setExpBeforeId(baselineE.id);
          setExpAfterId(latestE.id);
        }
      }

      let finalGeneral = mergedGeneral;
      if (finalGeneral.length === 0) {
        const demo = createSampleWorkbook();
        finalGeneral = [{
          id: `geral-demo-${Date.now()}`,
          label: 'Relatório de Estoque CDA (Demonstração)',
          uploadedAtIso: new Date().toISOString(),
          detectedDate: getTodayIsoDate(),
          workbook: demo,
          selectedSheetIndex: 0,
        }];
        setGeneralStockFiles(finalGeneral);
        const latestGeneral = finalGeneral[finalGeneral.length - 1];
        if (latestGeneral) setActiveGeneralStockId(latestGeneral.id);
      }

      let finalSorter = mergedSorter;
      if (finalSorter.length === 0) {
        const demo = createSampleSorterWorkbook();
        const sheet = demo.sheets[0];
        const criteria = detectDefaultSorterCriteria(sheet);
        const raw = sheet ? extractSorterRawRows(sheet, criteria) : { maxFileTimestampMs: null };
        finalSorter = [{
          id: `sorter-demo-${Date.now()}`,
          label: `Relatório Sorter Demo (${formatIsoDatePtBr(getTodayIsoDate())})`,
          extractedDate: getTodayIsoDate(),
          extractedAtIso: new Date().toISOString(),
          workbook: demo,
          selectedSheetIndex: 0,
          criteria,
          maxFileTimestampMs: raw.maxFileTimestampMs,
        }];
        setSorterSnapshots(finalSorter);
        const latestS = finalSorter[finalSorter.length - 1];
        if (latestS) setActiveSorterId(latestS.id);
      }

      let finalPicking = merged;
      if (finalPicking.length === 0) {
        const demo = createSampleWorkbook();
        finalPicking = [{
          id: `picking-demo-${Date.now()}`,
          label: 'Extração Base (13.11)',
          extractedDate: '2026-11-13',
          extractedAtIso: new Date().toISOString(),
          workbook: demo,
          selectedSheetIndex: 0,
          criteria: DEFAULT_CRITERIA,
        }];
        setSnapshots(finalPicking);
        const latest = finalPicking[finalPicking.length - 1];
        const baseline = findBaselineSnapshot(finalPicking) || finalPicking[0];
        if (latest && baseline) {
          setActiveSnapshotId(latest.id);
          setBeforeSnapshotId(baseline.id);
          setAfterSnapshotId(latest.id);
        }
      }

      // RECEBIMENTO permanece vazio até o upload de planilhas reais com posições de recebimento

      let finalExp = mergedExp;
      if (finalExp.length === 0) {
        const demo = createSampleWorkbook();
        finalExp = [{
          id: `exp-demo-${Date.now()}`,
          label: 'Expedição Base (13.11)',
          extractedDate: '2026-11-13',
          extractedAtIso: new Date().toISOString(),
          workbook: demo,
          selectedSheetIndex: 0,
          criteria: DEFAULT_CRITERIA,
        }];
        setExpSnapshots(finalExp);
        const latestE = finalExp[finalExp.length - 1];
        const baselineE = findBaselineSnapshot(finalExp) || finalExp[0];
        if (latestE && baselineE) {
          setExpActiveId(latestE.id);
          setExpBeforeId(baselineE.id);
          setExpAfterId(latestE.id);
        }
      }

      setMainSection('overview');
      setStorageReady(true);
      setBootstrapDone(true);
    }

    void bootstrap();

    return () => {
      cancelled = true;
    };
  }, [panelId, isSharedLinkMode]);

  const isDemoId = (id: string) => id.includes('-demo-');

  const needsCloudPublish = useMemo(() => {
    const realSnapshots = snapshots.filter((s) => !isDemoId(s.id));
    if (realSnapshots.length === 0) return false;
    if (realSnapshots.length !== cloudSnapshotHashes.size) return true;
    return realSnapshots.some((s) => {
      const sid = sanitizeFirestoreId(s.id);
      const cloudHash = cloudSnapshotHashes.get(sid);
      if (!cloudHash) return true;
      return cloudHash !== computePickingSnapshotHash(s);
    });
  }, [snapshots, cloudSnapshotHashes]);

  const needsSorterCloudPublish = useMemo(() => {
    const realSorter = sorterSnapshots.filter((s) => !isDemoId(s.id));
    if (realSorter.length === 0) return false;
    if (realSorter.length !== sorterCloudHashes.size) return true;
    return realSorter.some((s) => {
      const sid = sanitizeFirestoreId(s.id);
      const cloudHash = sorterCloudHashes.get(sid);
      if (!cloudHash) return true;
      return cloudHash !== computeSorterSnapshotHash(s);
    });
  }, [sorterSnapshots, sorterCloudHashes]);

  const needsGeneralCloudPublish = useMemo(() => {
    const realGeneral = generalStockFiles.filter((r) => !isDemoId(r.id));
    if (realGeneral.length === 0 && !generalStockMapping) return false;
    const localMapHash = generalStockMapping
      ? computeGeneralStockMappingHash(generalStockMapping)
      : '';
    if (localMapHash !== generalCloudMappingHash) return true;
    if (realGeneral.length !== generalCloudHashes.size) return true;
    return realGeneral.some((r) => {
      const rid = sanitizeFirestoreId(r.id);
      const cloudHash = generalCloudHashes.get(rid);
      if (!cloudHash) return true;
      return cloudHash !== computeGeneralStockReportHash(r, generalStockMapping);
    });
  }, [
    generalStockFiles,
    generalStockMapping,
    generalCloudHashes,
    generalCloudMappingHash,
  ]);

  const needsRecCloudPublish = useMemo(() => {
    const realRec = recSnapshots.filter((s) => !isDemoId(s.id));
    if (realRec.length === 0) return false;
    if (realRec.length !== recCloudHashes.size) return true;
    return realRec.some((s) => {
      const sid = sanitizeFirestoreId(s.id);
      const cloudHash = recCloudHashes.get(sid);
      if (!cloudHash) return true;
      return cloudHash !== computePickingSnapshotHash(s);
    });
  }, [recSnapshots, recCloudHashes]);

  const needsExpCloudPublish = useMemo(() => {
    const realExp = expSnapshots.filter((s) => !isDemoId(s.id));
    if (realExp.length === 0) return false;
    if (realExp.length !== expCloudHashes.size) return true;
    return realExp.some((s) => {
      const sid = sanitizeFirestoreId(s.id);
      const cloudHash = expCloudHashes.get(sid);
      if (!cloudHash) return true;
      return cloudHash !== computePickingSnapshotHash(s);
    });
  }, [expSnapshots, expCloudHashes]);

  const c1KardexSyncSignature = useMemo(
    () => computeC1KardexSyncSignature(snapshots, c1KardexFiles),
    [snapshots, c1KardexFiles]
  );

  const needsC1KardexPublish = useMemo(() => {
    const hasRealPicking = snapshots.some((s) => !isDemoId(s.id));
    if (!hasRealPicking || c1KardexFiles.length === 0) return false;
    return cloudC1KardexSig !== c1KardexSyncSignature;
  }, [snapshots, c1KardexFiles, cloudC1KardexSig, c1KardexSyncSignature]);

  // Sem listeners onSnapshot contínuos para garantir no máximo 1 leitura por aba na nuvem.

  const snapshotSyncSignature = useMemo(
    () => snapshots.map((s) => computePickingSnapshotHash(s)).join('|'),
    [snapshots]
  );

  const sorterSyncSignature = useMemo(
    () => sorterSnapshots.map((s) => computeSorterSnapshotHash(s)).join('|'),
    [sorterSnapshots]
  );

  const generalSyncSignature = useMemo(
    () =>
      `${computeGeneralStockMappingHash(generalStockMapping)}::${generalStockFiles
        .map((r) => computeGeneralStockReportHash(r, generalStockMapping))
        .join('|')}`,
    [generalStockFiles, generalStockMapping]
  );

  const recSyncSignature = useMemo(
    () => recSnapshots.map((s) => computePickingSnapshotHash(s)).join('|'),
    [recSnapshots]
  );

  const expSyncSignature = useMemo(
    () => expSnapshots.map((s) => computePickingSnapshotHash(s)).join('|'),
    [expSnapshots]
  );

  const getEffectiveOwnerUid = (preferredOwnerUid?: string | null): string =>
    auth.currentUser?.uid ||
    preferredOwnerUid ||
    cloudPanelOwnerUid ||
    sorterCloudOwnerUid ||
    generalCloudOwnerUid ||
    recCloudOwnerUid ||
    expCloudOwnerUid ||
    'panel_admin';

  // Shared links (?modo=leitura) are strictly read-only: no uploads, deletes, edits or cloud writes
  const canManageFiles = !isSharedLinkMode;

  const syncSnapshotsToCloud = async (
    listToPublish: SavedSnapshot[],
    ownerUid: string = getEffectiveOwnerUid(cloudPanelOwnerUid)
  ): Promise<boolean> => {
    if (isSharedLinkMode) return true;
    const realList = listToPublish.filter((s) => !isDemoId(s.id));
    if (realList.length === 0) return true;
    if (isFirestoreQuotaExceeded()) {
      return false;
    }
    setIsSyncingCloud(true);
    setCloudError(null);
    try {
      const sorted = sortSnapshotsChronologically(
        deduplicateSnapshotsByReportDate(realList)
      );
      const baseline = findBaselineSnapshot(sorted) || sorted[0];
      const latest = sorted[sorted.length - 1];
      if (!baseline || !latest) return true;
      const { publishedHashesMap, orderedDateLabels } = await publishSnapshotsToCloud(
        panelId,
        sorted,
        ownerUid,
        baseline.id,
        latest.id,
        pickingDeletedIdsRef.current
      );
      lastPublishedDatesRef.current = orderedDateLabels;
      cloudBootstrapOkRef.current.picking = true;
      setCloudSnapshotHashes(publishedHashesMap);
      setHasCloudPanel(true);
      setCloudPanelOwnerUid((prev) => prev || ownerUid);
      return true;
    } catch (err) {
      if (markQuotaStateIfNeeded(err)) return false;
      setCloudError('Não foi possível sincronizar o painel na nuvem agora.');
      return false;
    } finally {
      setIsSyncingCloud(false);
    }
  };

  const syncSorterSnapshotsToCloud = async (
    listToPublish: SorterSavedSnapshot[],
    ownerUid: string = getEffectiveOwnerUid(sorterCloudOwnerUid)
  ): Promise<boolean> => {
    if (isSharedLinkMode) return true;
    const realList = listToPublish.filter((s) => !isDemoId(s.id));
    if (realList.length === 0) return true;
    if (isFirestoreQuotaExceeded()) {
      return false;
    }
    setIsSyncingSorterCloud(true);
    setCloudError(null);
    try {
      const publishedHashesMap = await publishSorterSnapshotsToCloud(
        panelId,
        realList,
        ownerUid,
        sorterDeletedIdsRef.current
      );
      cloudBootstrapOkRef.current.sorter = true;
      setSorterCloudHashes(publishedHashesMap);
      setHasSorterCloudPanel(true);
      setSorterCloudOwnerUid((prev) => prev || ownerUid);
      return true;
    } catch (err) {
      if (markQuotaStateIfNeeded(err)) return false;
      setCloudError('Não foi possível sincronizar o painel Sorter na nuvem agora.');
      return false;
    } finally {
      setIsSyncingSorterCloud(false);
    }
  };

  const syncGeneralStockToCloud = async (
    listToPublish: GeneralStockFileRecord[],
    mappingToPublish: GeneralStockMappingConfig | null,
    ownerUid: string = getEffectiveOwnerUid(generalCloudOwnerUid)
  ): Promise<boolean> => {
    if (isSharedLinkMode) return true;
    if (listToPublish.length === 0 && !mappingToPublish) return true;
    if (isFirestoreQuotaExceeded()) {
      return false;
    }
    setIsSyncingGeneralCloud(true);
    setCloudError(null);
    try {
      const { reportHashes, mappingHash } = await publishGeneralStockToCloud(
        panelId,
        listToPublish,
        mappingToPublish,
        ownerUid,
        generalCloudHashes,
        generalCloudMappingHash,
        generalDeletedIdsRef.current
      );
      cloudBootstrapOkRef.current.general = true;
      setGeneralCloudHashes(reportHashes);
      setGeneralCloudMappingHash(mappingToPublish ? mappingHash : '');
      setHasGeneralCloudPanel(true);
      setGeneralCloudOwnerUid((prev) => prev || ownerUid);
      return true;
    } catch (err) {
      if (markQuotaStateIfNeeded(err)) return false;
      setCloudError('Não foi possível sincronizar o Estoque Geral na nuvem agora.');
      return false;
    } finally {
      setIsSyncingGeneralCloud(false);
    }
  };

  const syncC1KardexToCloud = async (
    snapshotsToUse: SavedSnapshot[] = snapshots,
    kardexToUse: C1KardexFileRecord[] = c1KardexFiles,
    generalToUse: GeneralStockFileRecord[] = generalStockFiles,
    ownerUid: string = getEffectiveOwnerUid(cloudPanelOwnerUid)
  ): Promise<boolean> => {
    if (isSharedLinkMode) return true;
    const realPicking = snapshotsToUse.filter((s) => !isDemoId(s.id));
    if (realPicking.length === 0 || kardexToUse.length === 0) return true;
    if (isFirestoreQuotaExceeded()) {
      return false;
    }
    setIsSyncingC1Kardex(true);
    try {
      const res = await publishC1KardexToCloud(
        panelId,
        realPicking,
        kardexToUse,
        generalToUse,
        ownerUid
      );
      cloudBootstrapOkRef.current.c1Kardex = true;
      setCloudC1KardexSig(res.sig);
      return res.ok;
    } catch (err) {
      if (markQuotaStateIfNeeded(err)) return false;
      console.warn('Não foi possível sincronizar o histórico C1- na nuvem agora:', err);
      return false;
    } finally {
      setIsSyncingC1Kardex(false);
    }
  };

  // Auto-sync PICKING whenever local data or bundle format version differs from cloud (works on both main app & shared link)
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.picking) return;
    if (!needsCloudPublish || isSyncingCloud) return;
    const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
    const attemptKey = `${ownerUid}::${snapshotSyncSignature}`;
    if (lastAutoSyncKeyRef.current === attemptKey) return;
    lastAutoSyncKeyRef.current = attemptKey;
    void syncSnapshotsToCloud(snapshots, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsCloudPublish,
    snapshotSyncSignature,
    quotaExceeded,
  ]);

  // Auto-sync compact C1- Kardex history whenever signature differs from cloud
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.c1Kardex) return;
    if (!needsC1KardexPublish || isSyncingC1Kardex) return;
    const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
    const attemptKey = `${ownerUid}::${c1KardexSyncSignature}`;
    if (lastAutoC1SyncKeyRef.current === attemptKey) return;
    lastAutoC1SyncKeyRef.current = attemptKey;
    void syncC1KardexToCloud(snapshots, c1KardexFiles, generalStockFiles, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsC1KardexPublish,
    cloudC1KardexSig,
    c1KardexSyncSignature,
    quotaExceeded,
  ]);

  // Auto-sync SORTER whenever local data differs from cloud
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.sorter) return;
    if (!needsSorterCloudPublish || isSyncingSorterCloud) return;
    const ownerUid = getEffectiveOwnerUid(sorterCloudOwnerUid);
    const attemptKey = `${ownerUid}::${sorterSyncSignature}`;
    if (lastAutoSorterSyncKeyRef.current === attemptKey) return;
    lastAutoSorterSyncKeyRef.current = attemptKey;
    void syncSorterSnapshotsToCloud(sorterSnapshots, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsSorterCloudPublish,
    sorterSyncSignature,
    quotaExceeded,
  ]);

  // Auto-sync ESTOQUE GERAL whenever local reports, De/Para mapping, or bundle format version differs from cloud
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.general) return;
    if (!needsGeneralCloudPublish || isSyncingGeneralCloud) return;
    const ownerUid = getEffectiveOwnerUid(generalCloudOwnerUid);
    const attemptKey = `${ownerUid}::${generalSyncSignature}`;
    if (lastAutoGeneralSyncKeyRef.current === attemptKey) return;
    lastAutoGeneralSyncKeyRef.current = attemptKey;
    void syncGeneralStockToCloud(generalStockFiles, generalStockMapping, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsGeneralCloudPublish,
    generalCloudHashes,
    generalSyncSignature,
    quotaExceeded,
  ]);

  const syncSectorSnapshotsToCloud = async (
    sector: 'recebimento' | 'expedicao',
    listToPublish: SavedSnapshot[],
    ownerUid: string = getEffectiveOwnerUid(
      sector === 'recebimento' ? recCloudOwnerUid : expCloudOwnerUid
    )
  ): Promise<boolean> => {
    if (isSharedLinkMode) return true;
    const realList = listToPublish.filter((s) => !isDemoId(s.id));
    if (realList.length === 0) return true;
    if (isFirestoreQuotaExceeded() || quotaExceeded) {
      return false;
    }
    const setSyncing = sector === 'recebimento' ? setIsSyncingRecCloud : setIsSyncingExpCloud;
    setSyncing(true);
    setCloudError(null);
    try {
      const sorted = sortSnapshotsChronologically(
        deduplicateSnapshotsByReportDate(realList)
      );
      const baseline = findBaselineSnapshot(sorted) || sorted[0];
      const latest = sorted[sorted.length - 1];
      if (!baseline || !latest) return true;
      const { publishedHashesMap } = await publishSnapshotsToCloud(
        getSectorCloudPanelId(panelId, sector),
        sorted,
        ownerUid,
        baseline.id,
        latest.id,
        sector === 'recebimento' ? recDeletedIdsRef.current : expDeletedIdsRef.current
      );
      if (sector === 'recebimento') {
        cloudBootstrapOkRef.current.rec = true;
        setRecCloudHashes(publishedHashesMap);
        setHasRecCloudPanel(true);
        setRecCloudOwnerUid((prev) => prev || ownerUid);
      } else {
        cloudBootstrapOkRef.current.exp = true;
        setExpCloudHashes(publishedHashesMap);
        setHasExpCloudPanel(true);
        setExpCloudOwnerUid((prev) => prev || ownerUid);
      }
      return true;
    } catch (err) {
      if (markQuotaStateIfNeeded(err)) return false;
      setCloudError('Não foi possível sincronizar este setor na nuvem agora.');
      return false;
    } finally {
      setSyncing(false);
    }
  };

  // Auto-sync RECEBIMENTO whenever local data or bundle format version differs from cloud
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.rec) return;
    if (!needsRecCloudPublish || isSyncingRecCloud) return;
    const ownerUid = getEffectiveOwnerUid(recCloudOwnerUid);
    const attemptKey = `${ownerUid}::${recSyncSignature}`;
    if (lastAutoRecSyncKeyRef.current === attemptKey) return;
    lastAutoRecSyncKeyRef.current = attemptKey;
    void syncSectorSnapshotsToCloud('recebimento', recSnapshots, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsRecCloudPublish,
    recSyncSignature,
    quotaExceeded,
  ]);

  // Auto-sync EXPEDIÇÃO whenever local data or bundle format version differs from cloud
  useEffect(() => {
    if (isFirestoreQuotaExceeded() || quotaExceeded) return;
    if (!bootstrapDone || !storageReady || !cloudBootstrapOkRef.current.exp) return;
    if (!needsExpCloudPublish || isSyncingExpCloud) return;
    const ownerUid = getEffectiveOwnerUid(expCloudOwnerUid);
    const attemptKey = `${ownerUid}::${expSyncSignature}`;
    if (lastAutoExpSyncKeyRef.current === attemptKey) return;
    lastAutoExpSyncKeyRef.current = attemptKey;
    void syncSectorSnapshotsToCloud('expedicao', expSnapshots, ownerUid);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    bootstrapDone,
    storageReady,
    currentUser,
    needsExpCloudPublish,
    expSyncSignature,
    quotaExceeded,
  ]);

  const recDerived = useMemo(
    () =>
      computeSectorSnapshotDerived(
        recSnapshots,
        recActiveId,
        recBeforeId,
        recAfterId,
        'overview',
        recFilter,
        'recebimento',
        activeModuleTab === 'recebimento'
      ),
    [recSnapshots, recActiveId, recBeforeId, recAfterId, recFilter, activeModuleTab]
  );

  const expDerived = useMemo(
    () =>
      computeSectorSnapshotDerived(
        expSnapshots,
        expActiveId,
        expBeforeId,
        expAfterId,
        expSection === 'recovered' ? 'recovered' : 'overview',
        expFilter,
        'expedicao',
        activeModuleTab === 'expedicao'
      ),
    [expSnapshots, expActiveId, expBeforeId, expAfterId, expSection, expFilter, activeModuleTab]
  );

  // PICKING derived views (referência principal sempre ancorada na data mais recente disponível)
  const orderedPickingSnapshots = useMemo(
    () => sortSnapshotsChronologically(snapshots),
    [snapshots]
  );

  const baselineSnapshot = useMemo(
    () => findBaselineSnapshot(orderedPickingSnapshots),
    [orderedPickingSnapshots]
  );

  const latestPickingSnapshot = useMemo(
    () => orderedPickingSnapshots[orderedPickingSnapshots.length - 1] || null,
    [orderedPickingSnapshots]
  );

  const activeSnapshot = useMemo(
    () =>
      latestPickingSnapshot ||
      orderedPickingSnapshots.find((s) => s.id === activeSnapshotId) ||
      null,
    [latestPickingSnapshot, orderedPickingSnapshots, activeSnapshotId]
  );

  const beforeSnap = useMemo(
    () =>
      orderedPickingSnapshots.find((s) => s.id === beforeSnapshotId) ||
      baselineSnapshot ||
      orderedPickingSnapshots[0] ||
      null,
    [orderedPickingSnapshots, beforeSnapshotId, baselineSnapshot]
  );

  const afterSnap = useMemo(
    () =>
      latestPickingSnapshot ||
      orderedPickingSnapshots.find((s) => s.id === afterSnapshotId) ||
      null,
    [latestPickingSnapshot, orderedPickingSnapshots, afterSnapshotId]
  );

  const workbook = activeSnapshot?.workbook || null;
  const selectedSheetIndex = activeSnapshot?.selectedSheetIndex ?? 0;
  const criteria = activeSnapshot?.criteria || DEFAULT_CRITERIA;
  const activeSheet = workbook?.sheets[selectedSheetIndex] || null;

  const columns = useMemo(() => {
    if (activeModuleTab !== 'inventario' || !activeSheet) return [];
    return getSheetColumns(activeSheet, criteria.hasHeaderRow);
  }, [activeModuleTab, activeSheet, criteria.hasHeaderRow]);

  const extraction = useMemo(() => {
    if (activeModuleTab !== 'inventario' || !activeSheet) return null;
    const raw = extractTransientData(activeSheet, criteria);
    return activeSnapshot ? applyOngoingDayCutoff(raw, activeSnapshot) : raw;
  }, [activeModuleTab, activeSheet, criteria, activeSnapshot]);

  const overviewExtraction = extraction;

  const comparisonExtractions = useMemo(() => {
    if (activeModuleTab !== 'inventario' || mainSection !== 'recovered') return [];
    const list = [];
    for (const snap of snapshots) {
      if (!snap || snap.id === activeSnapshot?.id) continue;
      const ext = extractTransientDataForSnapshot(snap);
      if (ext) list.push(ext);
    }
    return list;
  }, [activeModuleTab, mainSection, snapshots, activeSnapshot?.id]);

  const { availableDays, availablePositions } = useMemo(() => {
    const allExts = [overviewExtraction, ...comparisonExtractions].filter(
      (x): x is NonNullable<typeof overviewExtraction> => Boolean(x)
    );

    const dayMap = new Map<string, AvailableDateOption>();
    const codeSet = new Set<string>();

    for (const ext of allExts) {
      for (const d of ext.days) {
        if (!dayMap.has(d.key)) {
          dayMap.set(d.key, d);
        }
      }
      for (const rec of ext.records) {
        codeSet.add(rec.normalizedCode);
      }
    }

    const days = Array.from(dayMap.values()).sort((a, b) => {
      if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
      return a.label.localeCompare(b.label, 'pt-BR');
    });

    const codes = Array.from(codeSet).sort((a, b) =>
      a.localeCompare(b, 'pt-BR', { numeric: true })
    );

    return { availableDays: days, availablePositions: codes };
  }, [overviewExtraction, comparisonExtractions]);

  const filteredExtraction = useMemo(() => {
    if (!overviewExtraction) return null;
    return filterExtractionResult(overviewExtraction, globalFilter);
  }, [overviewExtraction, globalFilter]);

  const hasActiveFilter =
    globalFilter.selectedDateKeys.length > 0 || globalFilter.position !== 'ALL';

  // SORTER derived views (Colunas F, G, H + 48h / >1 semana)
  const activeSorterSnapshot = useMemo(
    () =>
      sorterSnapshots.find((s) => s.id === activeSorterId) ||
      sorterSnapshots[sorterSnapshots.length - 1] ||
      null,
    [sorterSnapshots, activeSorterId]
  );

  const sorterWorkbook = activeSorterSnapshot?.workbook || null;
  const sorterSelectedSheetIndex = activeSorterSnapshot?.selectedSheetIndex ?? 0;
  const activeSorterSheet = sorterWorkbook?.sheets[sorterSelectedSheetIndex] || null;

  const sorterColumns = useMemo(() => {
    if (activeModuleTab !== 'sorter' || !activeSorterSheet || activeSorterSnapshot?.isCloudCompact) {
      return [];
    }
    return getSheetColumns(
      activeSorterSheet,
      activeSorterSnapshot?.criteria.hasHeaderRow ?? true
    );
  }, [
    activeModuleTab,
    activeSorterSheet,
    activeSorterSnapshot?.isCloudCompact,
    activeSorterSnapshot?.criteria.hasHeaderRow,
  ]);

  const sorterAvailableDays = useMemo(
    () => (activeModuleTab === 'sorter' ? extractSorterAvailableDays(activeSorterSnapshot) : []),
    [activeModuleTab, activeSorterSnapshot]
  );

  const sorterAvailableList = useMemo(() => {
    if (activeModuleTab !== 'sorter' || !activeSorterSnapshot) return [];
    return extractSorterAnalytics(activeSorterSnapshot).availableSorters;
  }, [activeModuleTab, activeSorterSnapshot]);

  // ESTOQUE GERAL derived views
  const activeGeneralStockFile = useMemo(
    () =>
      generalStockFiles.find((f) => f.id === activeGeneralStockId) ||
      generalStockFiles[generalStockFiles.length - 1] ||
      null,
    [generalStockFiles, activeGeneralStockId]
  );

  const generalStockWorkbook = activeGeneralStockFile?.workbook || null;
  const generalStockSheetIndex = activeGeneralStockFile?.selectedSheetIndex ?? 0;

  const addAndPersistSnapshotsBatch = async (
    items: {
      wb: ParsedWorkbookData;
      sheetIdx: number;
      customLabel?: string;
      customDate?: string;
    }[],
    keepCurrentSection = false
  ) => {
    if (items.length === 0) return;

    const createdSnapshots: SavedSnapshot[] = [];
    const createdKardexRecords: C1KardexFileRecord[] = [];
    let hasExistingBaseline = snapshots.some((s) => Boolean(s.isBaseline));
    const baseTimestamp = Date.now();

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      if (!item) continue;
      const { wb, sheetIdx, customLabel, customDate } = item;
      const sheet = wb.sheets[sheetIdx];
      const snapCriteria: CriteriaConfig = {
        ...DEFAULT_CRITERIA,
        hasHeaderRow: sheet ? sheet.hasDetectedHeader : true,
      };
      const detectedDate =
        customDate ||
        detectIsoDateFromFilename(wb.fileName) ||
        detectMaxCalendarDateFromSheet(sheet, snapCriteria) ||
        getTodayIsoDate();
      const baseName = wb.fileName.replace(/\.[^.]+$/, '');
      const label = customLabel || `${baseName} (${formatIsoDatePtBr(detectedDate)})`;
      const is1311 =
        !hasExistingBaseline &&
        (isNovember13Text(wb.fileName) ||
          isNovember13Text(label) ||
          detectedDate.endsWith('-11-13'));
      if (is1311) hasExistingBaseline = true;

      // Chave determinística pela Data do Relatório (ex: 05.12 -> picking_2026-12-05)
      const id = buildReportDateSnapshotId('picking', detectedDate, is1311);

      // Agrupa saldos e chaves mínimas em memória no navegador por data da Coluna S
      const rawSnap: SavedSnapshot = {
        id,
        label,
        extractedDate: detectedDate,
        extractedAtIso: new Date(baseTimestamp + i).toISOString(),
        workbook: wb,
        selectedSheetIndex: sheetIdx,
        criteria: snapCriteria,
        isBaseline: is1311 ? true : undefined,
      };

      const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
      const compactPayload = compactSnapshotForCloud(
        rawSnap,
        panelId,
        ownerUid,
        true
      );
      // Preserva índice histórico C1- (ILPN -> C1-, PLT e PLT -> C1-) no IndexedDB local
      const extractedC1Index = sheet?.c1HistoryIndex || extractC1HistoryIndexFromSheet(sheet);

      // Reconstitui em memória sem linhas brutas de Excel para IndexedDB e navegação leve
      const newSnap: SavedSnapshot = {
        ...rehydrateCloudSnapshot(compactPayload),
        extractedDate: detectedDate,
        isBaseline: is1311 ? true : undefined,
        ...(extractedC1Index ? { c1HistoryIndex: extractedC1Index } : {}),
      };

      await saveSnapshot(newSnap, 'picking');
      createdSnapshots.push(newSnap);

      if (
        extractedC1Index &&
        (Object.keys(extractedC1Index.byPlt).length > 0 ||
          Object.keys(extractedC1Index.byIlpn).length > 0)
      ) {
        const kRec: C1KardexFileRecord = {
          id: `picking__${detectedDate}`,
          source: 'picking',
          reportDateIso: detectedDate,
          reportDateLabel: formatIsoDatePtBr(detectedDate) || detectedDate,
          fileName: wb.fileName,
          uploadedAtIso: rawSnap.extractedAtIso,
          byPlt: extractedC1Index.byPlt,
          byIlpn: extractedC1Index.byIlpn,
        };
        await saveC1KardexFile(kRec);
        createdKardexRecords.push(kRec);
      }
    }

    let nextKardexList = c1KardexFiles;
    if (createdKardexRecords.length > 0) {
      const kMap = new Map(c1KardexFiles.map((x) => [x.id, x]));
      for (const rec of createdKardexRecords) {
        kMap.set(rec.id, rec);
      }
      nextKardexList = Array.from(kMap.values()).sort((a, b) => {
        const d = b.reportDateIso.localeCompare(a.reportDateIso);
        if (d !== 0) return d;
        return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
      });
      setC1KardexFiles(nextKardexList);
    }

    const nextList = deduplicateSnapshotsByReportDate([
      ...snapshots.filter((s) => !isDemoId(s.id)),
      ...createdSnapshots,
    ]);
    const keptIds = new Set(nextList.map((s) => s.id));
    for (const oldSnap of snapshots) {
      if (!keptIds.has(oldSnap.id)) {
        void deleteSnapshotById(oldSnap.id, 'picking');
      }
    }
    for (const created of createdSnapshots) {
      if (!keptIds.has(created.id)) {
        void deleteSnapshotById(created.id, 'picking');
      }
    }

    const totalSaved = nextList.length;
    const baseline = findBaselineSnapshot(nextList) || nextList[0];
    const latest = nextList[nextList.length - 1];
    const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
    const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
    lastAutoSyncKeyRef.current = `${ownerUid}::${sig}`;

    setSnapshots(nextList);
    if (baseline && latest) {
      setBeforeSnapshotId(baseline.id);
      setAfterSnapshotId(latest.id);
      setActiveSnapshotId(latest.id);
    }

    if (!keepCurrentSection) {
      setMainSection('overview');
    }

    const uniqueDates = Array.from(
      new Set(createdSnapshots.map((s) => formatIsoDatePtBr(getSnapshotReportDateKey(s))))
    ).join(', ');

    const firstCreated = createdSnapshots[0];
    const summaryPrefix =
      createdSnapshots.length === 1 && firstCreated
        ? `Arquivo "${firstCreated.workbook.fileName}" lido em PICKING (Relatório ${formatIsoDatePtBr(
            getSnapshotReportDateKey(firstCreated)
          )} · Corte D-1: até ${formatIsoDatePtBr(getSnapshotCutoffDateKey(firstCreated))})`
        : `${createdSnapshots.length} arquivos lidos em PICKING (Datas do Relatório: ${uniqueDates})`;

    // Salva todo o estado consolidado da aba PICKING + histórico C1- na nuvem
    const [ok, okC1] = await Promise.all([
      syncSnapshotsToCloud(nextList, ownerUid),
      nextKardexList.length > 0
        ? syncC1KardexToCloud(nextList, nextKardexList, generalStockFiles, ownerUid)
        : Promise.resolve(true),
    ]);
    if (!ok) {
      lastAutoSyncKeyRef.current = '';
    }
    if (!okC1) {
      lastAutoC1SyncKeyRef.current = '';
    } else if (nextKardexList.length > 0) {
      lastAutoC1SyncKeyRef.current = `${ownerUid}::${computeC1KardexSyncSignature(nextList, nextKardexList)}`;
    }
    setUploadNotice(
      ok
        ? `${summaryPrefix} e sincronizados ao vivo (${totalSaved} ${
            totalSaved === 1 ? 'extração ativa' : 'extrações ativas'
          }). O link compartilhado já foi atualizado automaticamente.`
        : `${summaryPrefix} e gravados localmente (${totalSaved} ${
            totalSaved === 1 ? 'extração salva' : 'extrações salvas'
          }).`
    );
  };

  const addAndPersistSorterSnapshotsBatch = async (
    items: {
      wb: ParsedWorkbookData;
      sheetIdx: number;
      criteria: SorterCriteriaConfig;
      maxFileTimestampMs: number | null;
    }[]
  ) => {
    if (items.length === 0) return;

    const createdSnapshots: SorterSavedSnapshot[] = [];
    const baseTimestamp = Date.now();

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      if (!item) continue;
      const { wb, sheetIdx, criteria: detectedCriteria, maxFileTimestampMs } = item;
      const detectedDate =
        detectIsoDateFromFilename(wb.fileName) ||
        (maxFileTimestampMs ? formatLocalDateIso(maxFileTimestampMs) : null) ||
        getTodayIsoDate();
      // Chave determinística pela Data do Relatório (ex: 05.12 -> sorter_2026-12-05)
      const id = buildReportDateSnapshotId('sorter', detectedDate);
      const baseName = wb.fileName.replace(/\.[^.]+$/, '');
      const label = `${baseName} (${formatIsoDatePtBr(detectedDate)})`;

      const newSnap: SorterSavedSnapshot = {
        id,
        label,
        extractedDate: detectedDate,
        extractedAtIso: new Date(baseTimestamp + i).toISOString(),
        workbook: wb,
        selectedSheetIndex: sheetIdx,
        criteria: detectedCriteria,
        maxFileTimestampMs,
      };

      await saveSorterSnapshot(newSnap);
      createdSnapshots.push(newSnap);
    }

    // Indexa de forma única pela Data do Relatório (não pelo corte D-1)
    const nextList = deduplicateSorterSnapshotsByReportDate([
      ...sorterSnapshots.filter((s) => !isDemoId(s.id)),
      ...createdSnapshots,
    ]);
    const keptIds = new Set(nextList.map((s) => s.id));
    for (const old of sorterSnapshots) {
      if (!keptIds.has(old.id)) {
        void deleteSorterSnapshotById(old.id);
      }
    }
    for (const created of createdSnapshots) {
      if (!keptIds.has(created.id)) {
        void deleteSorterSnapshotById(created.id);
      }
    }

    const latest = createdSnapshots[createdSnapshots.length - 1] || nextList[nextList.length - 1];
    const ownerUid = getEffectiveOwnerUid(sorterCloudOwnerUid);
    const sig = nextList.map((s) => computeSorterSnapshotHash(s)).join('|');
    lastAutoSorterSyncKeyRef.current = `${ownerUid}::${sig}`;

    setSorterSnapshots(nextList);
    if (latest) {
      setActiveSorterId(latest.id);
    }
    setSorterSection('overview');
    setSorterDateKeys([]);
    setSorterFilter('ALL');

    const firstCreated = createdSnapshots[0];
    const summaryPrefix =
      createdSnapshots.length === 1 && firstCreated
        ? `Arquivo "${firstCreated.workbook.fileName}" lido em SORTER (Colunas F, G e H)`
        : `${createdSnapshots.length} arquivos lidos em SORTER (Colunas F, G e H)`;

    const ok = await syncSorterSnapshotsToCloud(nextList, ownerUid);
    if (!ok) {
      lastAutoSorterSyncKeyRef.current = '';
    }
    setUploadNotice(
      ok
        ? `${summaryPrefix} e sincronizado ao vivo! O mesmo link compartilhado já foi atualizado.`
        : `${summaryPrefix} e gravado localmente.`
    );
  };

  const addAndPersistGeneralStockFilesBatch = async (
    items: { wb: ParsedWorkbookData; sheetIdx: number }[],
    mappingNoticePrefix?: string,
    mappingOverride?: GeneralStockMappingConfig | null
  ) => {
    if (items.length === 0) return;

    const effectiveMapping =
      mappingOverride ?? generalStockMappingRef.current ?? generalStockMapping;
    const ownerUid = getEffectiveOwnerUid(generalCloudOwnerUid);
    const createdRecords: GeneralStockFileRecord[] = [];
    const createdKardexRecords: C1KardexFileRecord[] = [];
    const baseTimestamp = Date.now();

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      if (!item) continue;
      const { wb, sheetIdx } = item;
      const baseName = wb.fileName.replace(/\.[^.]+$/, '');
      const targetSheet = wb.sheets[sheetIdx] || wb.sheets[0];
      const detectedDate =
        detectIsoDateFromFilename(wb.fileName) ||
        detectMaxCalendarDateFromSheet(targetSheet, {
          ...DEFAULT_CRITERIA,
          hasHeaderRow: targetSheet ? targetSheet.hasDetectedHeader : true,
        }) ||
        getTodayIsoDate();
      // Chave determinística pela Data do Relatório (ex: 05.12 -> geral_2026-12-05)
      const id = buildReportDateSnapshotId('geral', detectedDate);
      const extractedC1Index =
        targetSheet?.c1HistoryIndex || extractC1HistoryIndexFromSheet(targetSheet);
      const uploadedAtIso = new Date(baseTimestamp + i).toISOString();

      if (
        extractedC1Index &&
        (Object.keys(extractedC1Index.byPlt).length > 0 ||
          Object.keys(extractedC1Index.byIlpn).length > 0)
      ) {
        const kRec: C1KardexFileRecord = {
          id: `estoque_geral__${detectedDate}`,
          source: 'estoque_geral',
          reportDateIso: detectedDate,
          reportDateLabel: formatIsoDatePtBr(detectedDate) || detectedDate,
          fileName: wb.fileName,
          uploadedAtIso,
          byPlt: extractedC1Index.byPlt,
          byIlpn: extractedC1Index.byIlpn,
        };
        await saveC1KardexFile(kRec);
        createdKardexRecords.push(kRec);
      }

      const rawRecord: GeneralStockFileRecord = {
        id,
        label: baseName,
        uploadedAtIso,
        detectedDate,
        workbook: wb,
        selectedSheetIndex: sheetIdx,
      };
      // Compacta imediatamente para buckets leves (libera dezenas/centenas de MB de linhas brutas da RAM e IndexedDB)
      const record = compactGeneralStockFileRecord(rawRecord, effectiveMapping);
      await saveGeneralStockFile(record);
      createdRecords.push(record);
    }

    let nextKardexList = c1KardexFiles;
    if (createdKardexRecords.length > 0) {
      const kMap = new Map(c1KardexFiles.map((x) => [x.id, x]));
      for (const rec of createdKardexRecords) {
        kMap.set(rec.id, rec);
      }
      nextKardexList = Array.from(kMap.values()).sort((a, b) => {
        const d = b.reportDateIso.localeCompare(a.reportDateIso);
        if (d !== 0) return d;
        return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
      });
      setC1KardexFiles(nextKardexList);
    }

    const existingNonDemo = generalStockFiles.filter((r) => !isDemoId(r.id));
    const preparedExisting =
      mappingOverride && mappingOverride.rules.length > 0
        ? existingNonDemo.map((r) =>
            reprocessGeneralStockReportWithMapping(r, mappingOverride)
          )
        : existingNonDemo;

    const nextList = deduplicateGeneralStockFilesByReportDate([
      ...preparedExisting,
      ...createdRecords,
    ]);
    const keptIds = new Set(nextList.map((r) => r.id));
    const createdIds = new Set(createdRecords.map((r) => r.id));

    if (mappingOverride && mappingOverride.rules.length > 0) {
      for (const existingRec of nextList) {
        if (createdIds.has(existingRec.id)) continue;
        await saveGeneralStockFile(existingRec);
      }
    }

    for (const old of generalStockFiles) {
      if (!keptIds.has(old.id)) {
        void deleteGeneralStockFileById(old.id);
      }
    }
    for (const created of createdRecords) {
      if (!keptIds.has(created.id)) {
        void deleteGeneralStockFileById(created.id);
      }
    }
    const latest = nextList[nextList.length - 1];
    const sig = `${computeGeneralStockMappingHash(effectiveMapping)}::${nextList
      .map((r) => computeGeneralStockReportHash(r, effectiveMapping))
      .join('|')}`;
    lastAutoGeneralSyncKeyRef.current = `${ownerUid}::${sig}`;

    setGeneralStockFiles(nextList);
    if (latest) {
      setActiveGeneralStockId(latest.id);
    }
    const firstRecord = createdRecords[0];
    const reportMsg =
      createdRecords.length === 1 && firstRecord
        ? `Relatório "${firstRecord.workbook.fileName}" processado em ESTOQUE GERAL.`
        : `${createdRecords.length} relatórios processados em ESTOQUE GERAL.`;
    const baseNotice = mappingNoticePrefix ? `${mappingNoticePrefix} · ${reportMsg}` : reportMsg;

    const [ok, okC1] = await Promise.all([
      syncGeneralStockToCloud(nextList, effectiveMapping, ownerUid),
      createdKardexRecords.length > 0 && snapshots.some((s) => !isDemoId(s.id))
        ? syncC1KardexToCloud(snapshots, nextKardexList, nextList, ownerUid)
        : Promise.resolve(true),
    ]);
    if (!ok) {
      lastAutoGeneralSyncKeyRef.current = '';
    }
    if (!okC1) {
      lastAutoC1SyncKeyRef.current = '';
    } else if (createdKardexRecords.length > 0 && snapshots.some((s) => !isDemoId(s.id))) {
      lastAutoC1SyncKeyRef.current = `${ownerUid}::${computeC1KardexSyncSignature(snapshots, nextKardexList)}`;
    }
    setUploadNotice(
      ok
        ? `${baseNotice} Sincronizado ao vivo! O link compartilhado já foi atualizado.`
        : baseNotice
    );
  };

  const addAndPersistSectorSnapshotsBatch = async (
    sector: 'recebimento' | 'expedicao',
    items: {
      wb: ParsedWorkbookData;
      sheetIdx: number;
      criteria: CriteriaConfig;
      expedicaoData?: ExpedicaoCloudSummary;
    }[],
    keepCurrentSection = false
  ) => {
    if (items.length === 0) return;

    const existingList = sector === 'recebimento' ? recSnapshots : expSnapshots;
    let hasExistingBaseline = existingList.some((s) => Boolean(s.isBaseline));
    const baseTimestamp = Date.now();
    const sectorLabel = sector === 'recebimento' ? 'RECEBIMENTO' : 'EXPEDIÇÃO';

    const prepared = items.map((item, i) => {
      const sheet = item.wb.sheets[item.sheetIdx];
      const detectedDate =
        detectIsoDateFromFilename(item.wb.fileName) ||
        (sector === 'expedicao' ? null : detectMaxCalendarDateFromSheet(sheet, item.criteria)) ||
        getTodayIsoDate();
      return { ...item, detectedDate, idx: i };
    });

    let earliestIdx = -1;
    if (sector !== 'recebimento' && !hasExistingBaseline && prepared.length > 0) {
      earliestIdx = 0;
      for (let i = 1; i < prepared.length; i++) {
        const curr = prepared[i];
        const earliest = prepared[earliestIdx];
        if (curr && earliest && curr.detectedDate < earliest.detectedDate) {
          earliestIdx = i;
        }
      }
    }

    const createdSnapshots: SavedSnapshot[] = [];
    for (let i = 0; i < prepared.length; i++) {
      const prep = prepared[i];
      if (!prep) continue;
      const { wb, sheetIdx, criteria: snapCriteria, detectedDate, expedicaoData } = prep;
      const baseName = wb.fileName.replace(/\.[^.]+$/, '');
      const label = `${baseName} (${formatIsoDatePtBr(detectedDate)})`;
      const isBaseSector =
        sector === 'recebimento'
          ? !hasExistingBaseline &&
            (isNovember13Text(wb.fileName) ||
              isNovember13Text(label) ||
              detectedDate.endsWith('-11-13'))
          : !hasExistingBaseline && i === earliestIdx;
      if (sector === 'recebimento' && isBaseSector) {
        hasExistingBaseline = true;
      }
      const id = buildReportDateSnapshotId(
        sector === 'recebimento' ? 'rec' : 'exp',
        detectedDate,
        isBaseSector
      );
      const rawSnap: SavedSnapshot = {
        id,
        label,
        extractedDate: detectedDate,
        extractedAtIso: new Date(baseTimestamp + i).toISOString(),
        workbook: wb,
        selectedSheetIndex: sheetIdx,
        criteria: snapCriteria,
        isBaseline: isBaseSector ? true : undefined,
        expedicaoData,
      };
      const sectorPanelId = getSectorCloudPanelId(panelId, sector);
      const ownerUid = getEffectiveOwnerUid(
        sector === 'recebimento' ? recCloudOwnerUid : expCloudOwnerUid
      );
      const compactPayload = compactSnapshotForCloud(
        rawSnap,
        sectorPanelId,
        ownerUid,
        true
      );
      const newSnap: SavedSnapshot = {
        ...rehydrateCloudSnapshot(compactPayload),
        extractedDate: detectedDate,
        isBaseline: isBaseSector ? true : undefined,
        expedicaoData: expedicaoData || compactPayload.expedicaoData,
      };
      await saveSnapshot(newSnap, sector);
      createdSnapshots.push(newSnap);
    }

    const nextList = deduplicateSnapshotsByReportDate([
      ...existingList.filter((s) => !isDemoId(s.id)),
      ...createdSnapshots,
    ]);
    const keptIds = new Set(nextList.map((s) => s.id));
    for (const oldSnap of existingList) {
      if (!keptIds.has(oldSnap.id)) {
        void deleteSnapshotById(oldSnap.id, sector);
      }
    }
    for (const created of createdSnapshots) {
      if (!keptIds.has(created.id)) {
        void deleteSnapshotById(created.id, sector);
      }
    }

    const baseline = findBaselineSnapshot(nextList) || nextList[0];
    const latest = nextList[nextList.length - 1];
    const ownerUid = getEffectiveOwnerUid(
      sector === 'recebimento' ? recCloudOwnerUid : expCloudOwnerUid
    );
    const syncRef = sector === 'recebimento' ? lastAutoRecSyncKeyRef : lastAutoExpSyncKeyRef;
    const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
    syncRef.current = `${ownerUid}::${sig}`;

    if (sector === 'recebimento') {
      setRecSnapshots(nextList);
      if (baseline && latest) {
        setRecBeforeId(baseline.id);
        setRecAfterId(latest.id);
        setRecActiveId(latest.id);
      }
    } else {
      setExpSnapshots(nextList);
      if (baseline && latest) {
        setExpBeforeId(baseline.id);
        setExpAfterId(latest.id);
        setExpActiveId(latest.id);
      }
      if (!keepCurrentSection) setExpSection('overview');
    }

    const uniqueDates = Array.from(
      new Set(createdSnapshots.map((s) => formatIsoDatePtBr(getSnapshotReportDateKey(s))))
    ).join(', ');
    const firstCreated = createdSnapshots[0];
    const summaryPrefix =
      createdSnapshots.length === 1 && firstCreated
        ? sector === 'recebimento'
          ? `Arquivo "${firstCreated.workbook.fileName}" lido em ${sectorLabel} (Relatório ${formatIsoDatePtBr(
              getSnapshotReportDateKey(firstCreated)
            )})`
          : firstCreated.expedicaoData
            ? `Arquivo "${firstCreated.workbook.fileName}" lido em ${sectorLabel} (${formatPtBrNumber(
                firstCreated.expedicaoData.totalPecas
              )} peças · ${formatPtBrNumber(
                firstCreated.expedicaoData.uniqueOlpns
              )} OLPNs · ${formatPtBrNumber(
                firstCreated.expedicaoData.uniqueSkus
              )} SKUs · ${formatPtBrNumber(firstCreated.expedicaoData.uniquePlts)} PLTs)`
            : `Arquivo "${firstCreated.workbook.fileName}" lido em ${sectorLabel} (Relatório ${formatIsoDatePtBr(
                getSnapshotReportDateKey(firstCreated)
              )})`
        : `${createdSnapshots.length} arquivos lidos em ${sectorLabel} (Datas do Relatório: ${uniqueDates})`;

    const ok = await syncSectorSnapshotsToCloud(sector, nextList, ownerUid);
    if (!ok) syncRef.current = '';
    setUploadNotice(
      ok
        ? `${summaryPrefix} e sincronizados ao vivo (${nextList.length} ${
            nextList.length === 1 ? 'extração' : 'extrações'
          }). O link compartilhado já foi atualizado.`
        : `${summaryPrefix} e gravados localmente.`
    );
  };

  // Stage selected files in confirmation lock modal before parsing into any tab
  const handleFilesSelected = (files: File[]) => {
    if (files.length === 0) return;
    setParseError(null);
    setPendingTargetTab(activeModuleTab);
    setPendingUploadFiles(files);
  };

  const handleConfirmPendingUpload = async () => {
    if (pendingUploadFiles.length === 0) return;
    const targetTabMeta = MODULE_TABS.find((t) => t.id === pendingTargetTab);
    if (!targetTabMeta?.configured) return;

    const filesToParse = [...pendingUploadFiles];
    const targetTab = pendingTargetTab;
    const generalIntent = generalUploadIntentRef.current;
    generalUploadIntentRef.current = 'auto';
    setPendingUploadFiles([]);
    setActiveModuleTab(targetTab);
    if (targetTab === 'estoque_geral') {
      setGeneralExpanded(true);
    } else if (targetTab === 'inventario') {
      setInventoryExpanded(true);
    } else if (targetTab === 'sorter') {
      setSorterExpanded(true);
    } else if (targetTab === 'expedicao') {
      setExpExpanded(true);
    }
    setIsLoading(true);
    setLoadingStatus(null);
    setParseError(null);
    setUploadNotice(null);
    try {
      if (targetTab === 'estoque_geral') {
        const parsedReportItems: { wb: ParsedWorkbookData; sheetIdx: number }[] = [];
        let lastMappingCfg: GeneralStockMappingConfig | null = null;

        for (let idx = 0; idx < filesToParse.length; idx++) {
          const file = filesToParse[idx];
          if (!file) continue;
          setLoadingStatus(
            filesToParse.length > 1
              ? `Lendo arquivo ${idx + 1} de ${filesToParse.length} em ESTOQUE GERAL: ${file.name}...`
              : `Lendo arquivo em ESTOQUE GERAL: ${file.name}...`
          );
          await new Promise((resolve) => setTimeout(resolve, 16));

          const parsed = await parseSpreadsheetFile(file, {
            keepAllRows: true,
            maxRows: 300000,
          });
          if (parsed.sheets.length === 0 || parsed.sheets.every((s) => s.rowCount === 0)) {
            throw new Error(
              `A planilha "${file.name}" está vazia ou não possui células legíveis.`
            );
          }

          const fileRole: 'mapping' | 'report' =
            generalIntent !== 'auto'
              ? generalIntent
              : detectGeneralStockFileKind(parsed);

          if (fileRole === 'mapping') {
            const mappingCfg = extractMappingFromWorkbook(parsed);
            if (mappingCfg.rules.length === 0) {
              throw new Error(
                `Não foram encontradas posições válidas na planilha De/Para "${file.name}".`
              );
            }
            await saveGeneralStockMapping(mappingCfg);
            generalStockMappingRef.current = mappingCfg;
            setGeneralStockMapping(mappingCfg);
            lastMappingCfg = mappingCfg;
          } else {
            const bestSheetIdx = findBestGeneralStockReportSheetIndex(parsed.sheets);
            const prunedWb: ParsedWorkbookData = {
              ...parsed,
              sheets: parsed.sheets.map((s, sIdx) =>
                sIdx === bestSheetIdx ? s : { ...s, rows: [] }
              ),
            };
            parsedReportItems.push({
              wb: prunedWb,
              sheetIdx: bestSheetIdx,
            });
          }
        }

        const mappingNotice = lastMappingCfg
          ? `De/Para "${lastMappingCfg.fileName}" (aba "${lastMappingCfg.sheetName}") atualizado (${lastMappingCfg.rules.length.toLocaleString('pt-BR')} posições)`
          : undefined;

        if (parsedReportItems.length > 0) {
          setLoadingStatus('Salvando e processando Relatório de Estoque CDA...');
          await addAndPersistGeneralStockFilesBatch(
            parsedReportItems,
            mappingNotice,
            lastMappingCfg ?? generalStockMappingRef.current ?? generalStockMapping
          );
        } else if (mappingNotice) {
          const ownerUid = getEffectiveOwnerUid(generalCloudOwnerUid);
          const nextMap = lastMappingCfg ?? generalStockMappingRef.current ?? generalStockMapping;
          if (nextMap) {
            const reprocessedFiles = generalStockFiles.map((r) =>
              reprocessGeneralStockReportWithMapping(r, nextMap)
            );
            if (reprocessedFiles.length > 0) {
              setLoadingStatus(
                `Reprocessando ${reprocessedFiles.length} ${
                  reprocessedFiles.length === 1 ? 'relatório' : 'relatórios'
                } de estoque com o novo De/Para...`
              );
              setGeneralStockFiles(reprocessedFiles);
              for (const rec of reprocessedFiles) {
                if (isDemoId(rec.id)) continue;
                await saveGeneralStockFile(rec);
              }
            }
            const sig = `${computeGeneralStockMappingHash(nextMap)}::${reprocessedFiles
              .map((r) => computeGeneralStockReportHash(r, nextMap))
              .join('|')}`;
            lastAutoGeneralSyncKeyRef.current = `${ownerUid}::${sig}`;
            const ok = await syncGeneralStockToCloud(
              reprocessedFiles,
              nextMap,
              ownerUid
            );
            if (!ok) lastAutoGeneralSyncKeyRef.current = '';
            const reprocessSuffix =
              reprocessedFiles.length > 0
                ? ` · ${reprocessedFiles.length} ${
                    reprocessedFiles.length === 1
                      ? 'relatório de estoque reprocessado'
                      : 'relatórios de estoque reprocessados'
                  } na hora`
                : '';
            setUploadNotice(
              ok
                ? `${mappingNotice}${reprocessSuffix}. Sincronizado ao vivo no link compartilhado.`
                : `${mappingNotice}${reprocessSuffix}.`
            );
          } else {
            setUploadNotice(`${mappingNotice}.`);
          }
        }
        return;
      }

      if (targetTab === 'recebimento') {
        const parsedRecebimentoItems: {
          wb: ParsedWorkbookData;
          sheetIdx: number;
          criteria: CriteriaConfig;
        }[] = [];

        const baseRecebimentoCriteria: CriteriaConfig = {
          ...DEFAULT_CRITERIA,
          positionMatchMode: 'recebimento',
        };

        for (let idx = 0; idx < filesToParse.length; idx++) {
          const file = filesToParse[idx];
          if (!file) continue;
          setLoadingStatus(
            filesToParse.length > 1
              ? `Lendo arquivo ${idx + 1} de ${filesToParse.length} em RECEBIMENTO: ${file.name}...`
              : `Lendo arquivo em RECEBIMENTO: ${file.name}...`
          );
          await new Promise((resolve) => setTimeout(resolve, 16));

          const parsed = await parseSpreadsheetFile(file, { recebimentoOnly: true });
          if (parsed.sheets.length === 0 || parsed.sheets.every((s) => s.rowCount === 0)) {
            throw new Error(
              `A planilha "${file.name}" está vazia ou não possui células legíveis.`
            );
          }

          const bestSheetIdx = findBestInventorySheetIndex(
            parsed.sheets,
            baseRecebimentoCriteria
          );
          const chosenSheet = parsed.sheets[bestSheetIdx];
          if (!chosenSheet) {
            throw new Error(`Nenhuma aba legível encontrada em "${file.name}".`);
          }

          const checkCriteria: CriteriaConfig = {
            ...baseRecebimentoCriteria,
            hasHeaderRow: chosenSheet.hasDetectedHeader,
          };
          const checkExt = extractTransientData(chosenSheet, checkCriteria);
          if (checkExt.records.length === 0) {
            throw new Error(
              `Nenhuma posição de RECEBIMENTO (NUMEROS 1-1000, AJUSTEREC, AJUSTESTR, CQ, DEVO, HIGHTIMEPICK, HIGHTIMEREIT, IMPAJUSTE, IMPORTED, IMPPREARM, MESAPROC, PREARM ou STRC) foi encontrada na Coluna C de "${file.name}". Verifique se as colunas seguem o padrão (C=Posição, L=Quantidade, S=Data).`
            );
          }

          const prunedWorkbook: ParsedWorkbookData = {
            ...parsed,
            sheets: parsed.sheets.map((s, sIdx) =>
              sIdx === bestSheetIdx ? s : { ...s, rows: [] }
            ),
          };
          parsedRecebimentoItems.push({
            wb: prunedWorkbook,
            sheetIdx: bestSheetIdx,
            criteria: checkCriteria,
          });
        }

        setLoadingStatus('Salvando extrações de RECEBIMENTO...');
        await addAndPersistSectorSnapshotsBatch('recebimento', parsedRecebimentoItems, true);
        return;
      }

      if (targetTab === 'expedicao') {
        const sectorLabel = 'EXPEDIÇÃO';
        const parsedSectorItems: {
          wb: ParsedWorkbookData;
          sheetIdx: number;
          criteria: CriteriaConfig;
          expedicaoData: ExpedicaoCloudSummary;
        }[] = [];

        for (let idx = 0; idx < filesToParse.length; idx++) {
          const file = filesToParse[idx];
          if (!file) continue;
          setLoadingStatus(
            filesToParse.length > 1
              ? `Lendo arquivo ${idx + 1} de ${filesToParse.length} em ${sectorLabel}: ${file.name}...`
              : `Lendo arquivo em ${sectorLabel}: ${file.name}...`
          );
          await new Promise((resolve) => setTimeout(resolve, 16));

          const parsed = await parseSpreadsheetFile(file, {
            keepAllRows: true,
            maxRows: 300000,
          });
          if (parsed.sheets.length === 0 || parsed.sheets.every((s) => s.rowCount === 0)) {
            throw new Error(
              `A planilha "${file.name}" está vazia ou não possui células legíveis.`
            );
          }

          const bestSheetIdx = findBestExpedicaoSheetIndex(parsed.sheets);
          const chosenSheet = parsed.sheets[bestSheetIdx];
          if (!chosenSheet) {
            throw new Error(`Nenhuma aba legível encontrada em "${file.name}".`);
          }

          const expedicaoData = extractExpedicaoFromSheet(chosenSheet);
          if (expedicaoData.totalRows === 0) {
            throw new Error(
              `Nenhum dado válido de EXPEDIÇÃO foi encontrado em "${file.name}". Verifique se a planilha possui Coluna B (OLPN), Coluna C (SKU), Coluna D (PLT) e Coluna J (Peças/Quantidade).`
            );
          }

          const expCriteria: CriteriaConfig = {
            ...DEFAULT_CRITERIA,
            positionColLetter: 'D',
            quantityColLetter: 'J',
            dateColLetter: 'S',
            hasHeaderRow: chosenSheet.hasDetectedHeader,
            positionMatchMode: 'expedicao',
          };

          const compactLightSheet = {
            ...chosenSheet,
            rows: chosenSheet.rows.slice(0, 1),
            isCloudCompact: true,
          };

          const prunedWorkbook: ParsedWorkbookData = {
            ...parsed,
            sheets: parsed.sheets.map((s, sIdx) =>
              sIdx === bestSheetIdx ? compactLightSheet : { ...s, rows: [] }
            ),
          };
          parsedSectorItems.push({
            wb: prunedWorkbook,
            sheetIdx: bestSheetIdx,
            criteria: expCriteria,
            expedicaoData,
          });
        }

        setLoadingStatus(`Salvando visão de ${sectorLabel}...`);
        await addAndPersistSectorSnapshotsBatch('expedicao', parsedSectorItems, true);
        return;
      }

      if (targetTab === 'sorter') {
        const parsedSorterItems: {
          wb: ParsedWorkbookData;
          sheetIdx: number;
          criteria: SorterCriteriaConfig;
          maxFileTimestampMs: number | null;
        }[] = [];

        for (let idx = 0; idx < filesToParse.length; idx++) {
          const file = filesToParse[idx];
          if (!file) continue;
          setLoadingStatus(
            filesToParse.length > 1
              ? `Lendo arquivo Sorter ${idx + 1} de ${filesToParse.length}: ${file.name}...`
              : `Lendo arquivo Sorter (Colunas F, G e H): ${file.name}...`
          );
          await new Promise((resolve) => setTimeout(resolve, 16));

          const parsed = await parseSpreadsheetFile(file, { keepAllRows: true });
          if (parsed.sheets.length === 0 || parsed.sheets.every((s) => s.rowCount === 0)) {
            throw new Error(
              `A planilha "${file.name}" está vazia ou não possui células legíveis.`
            );
          }

          const bestSheetIdx = findBestSorterFGHSheetIndex(parsed.sheets);
          const chosenSheet = parsed.sheets[bestSheetIdx];
          const detectedCriteria = detectDefaultSorterCriteria(chosenSheet);
          const checkExt = chosenSheet
            ? extractSorterRawRows(chosenSheet, detectedCriteria)
            : null;
          if (!checkExt || checkExt.rows.length === 0) {
            throw new Error(
              `Nenhum registro legível encontrado nas Colunas F, G e H de "${file.name}". Verifique o arquivo selecionado.`
            );
          }

          parsedSorterItems.push({
            wb: parsed,
            sheetIdx: bestSheetIdx,
            criteria: detectedCriteria,
            maxFileTimestampMs: checkExt.maxFileTimestampMs,
          });
        }

        setLoadingStatus('Salvando e analisando dados do Sorter...');
        await addAndPersistSorterSnapshotsBatch(parsedSorterItems);
        return;
      }

      const parsedItems: { wb: ParsedWorkbookData; sheetIdx: number }[] = [];
      for (let idx = 0; idx < filesToParse.length; idx++) {
        const file = filesToParse[idx];
        if (!file) continue;
        setLoadingStatus(
          filesToParse.length > 1
            ? `Lendo arquivo ${idx + 1} de ${filesToParse.length}: ${file.name}...`
            : `Lendo arquivo: ${file.name}...`
        );
        // Yield a frame so browser paints progress and GCs previous workbook buffer
        await new Promise((resolve) => setTimeout(resolve, 16));

        const parsed = await parseSpreadsheetFile(file);
        if (parsed.sheets.length === 0 || parsed.sheets.every((s) => s.rowCount === 0)) {
          throw new Error(
            `A planilha "${file.name}" está vazia ou não possui células legíveis.`
          );
        }
        const bestSheetIdx = findBestInventorySheetIndex(parsed.sheets, DEFAULT_CRITERIA);
        const chosenSheet = parsed.sheets[bestSheetIdx];
        const checkCriteria: CriteriaConfig = {
          ...DEFAULT_CRITERIA,
          hasHeaderRow: chosenSheet ? chosenSheet.hasDetectedHeader : true,
        };
        const checkExt = chosenSheet ? extractTransientData(chosenSheet, checkCriteria) : null;
        if (!checkExt || checkExt.records.length === 0) {
          throw new Error(
            `Nenhum registro PICSHORT, SUBIDA ou RUA foi encontrado na Coluna C de "${file.name}". Verifique se o delimitador/colunas do arquivo estão no padrão (C=Posição, L=Quantidade, S=Data).`
          );
        }
        // Discard unused secondary sheets' row arrays to minimize memory usage
        const prunedWorkbook: ParsedWorkbookData = {
          ...parsed,
          sheets: parsed.sheets.map((s, sIdx) => (sIdx === bestSheetIdx ? s : { ...s, rows: [] })),
        };
        parsedItems.push({ wb: prunedWorkbook, sheetIdx: bestSheetIdx });
      }
      setLoadingStatus('Salvando extrações...');
      await addAndPersistSnapshotsBatch(parsedItems, true);
    } catch (err) {
      setParseError(
        err instanceof Error ? err.message : 'Não foi possível interpretar os arquivos.'
      );
    } finally {
      setIsLoading(false);
      setLoadingStatus(null);
    }
  };

  const handleLoadDemo = async () => {
    setParseError(null);
    const demo = createSampleWorkbook();
    await addAndPersistSnapshotsBatch([
      { wb: demo, sheetIdx: 0, customLabel: 'Extração Base (13.11)', customDate: '2026-11-13' },
    ]);
  };

  const handleLoadGeneralStockDemo = async () => {
    setParseError(null);
    const demo = createSampleWorkbook();
    await addAndPersistGeneralStockFilesBatch(
      [{ wb: demo, sheetIdx: 0 }],
      'Dados de Demonstração de Estoque Geral carregados com sucesso!'
    );
  };

  const handleLoadSorterDemo = async () => {
    setParseError(null);
    const demo = createSampleSorterWorkbook();
    const sheetIdx = 0;
    const sheet = demo.sheets[sheetIdx];
    const criteria: SorterCriteriaConfig = detectDefaultSorterCriteria(sheet);
    const raw = sheet ? extractSorterRawRows(sheet, criteria) : { maxFileTimestampMs: null };
    await addAndPersistSorterSnapshotsBatch([
      {
        wb: demo,
        sheetIdx,
        criteria,
        maxFileTimestampMs: raw.maxFileTimestampMs,
      },
    ]);
  };

  const updateActiveSnapshot = async (updater: (snap: SavedSnapshot) => SavedSnapshot) => {
    if (!activeSnapshot) return;
    const updated = updater(activeSnapshot);
    const nextList = snapshots.map((s) => (s.id === updated.id ? updated : s));
    const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
    const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
    lastAutoSyncKeyRef.current = `${ownerUid}::${sig}`;
    setSnapshots(nextList);
    await saveSnapshot(updated, 'picking');
    const ok = await syncSnapshotsToCloud(nextList, ownerUid);
    if (!ok) lastAutoSyncKeyRef.current = '';
  };

  const updateActiveSorterSnapshot = async (
    updater: (snap: SorterSavedSnapshot) => SorterSavedSnapshot
  ) => {
    if (!activeSorterSnapshot) return;
    const updated = updater(activeSorterSnapshot);
    const nextList = sorterSnapshots.map((s) => (s.id === updated.id ? updated : s));
    const ownerUid = getEffectiveOwnerUid(sorterCloudOwnerUid);
    const sig = nextList.map((s) => computeSorterSnapshotHash(s)).join('|');
    lastAutoSorterSyncKeyRef.current = `${ownerUid}::${sig}`;
    setSorterSnapshots(nextList);
    await saveSorterSnapshot(updated);
    const ok = await syncSorterSnapshotsToCloud(nextList, ownerUid);
    if (!ok) lastAutoSorterSyncKeyRef.current = '';
  };

  const handleDeleteSnapshot = async (snapshotId: string) => {
    pickingDeletedIdsRef.current = Array.from(
      new Set([...pickingDeletedIdsRef.current, sanitizeFirestoreId(snapshotId)])
    );
    await deleteSnapshotById(snapshotId, 'picking');
    const nextList = deduplicateSnapshotsByReportDate(
      snapshots.filter((s) => s.id !== snapshotId)
    );
    const ownerUid = getEffectiveOwnerUid(cloudPanelOwnerUid);
    if (nextList.length === 0) {
      try {
        await clearCloudPanelSnapshots(panelId);
        setHasCloudPanel(false);
      } catch (err) {
        console.warn('Erro ao limpar painel na nuvem:', err);
      }
      lastAutoSyncKeyRef.current = '';
      setCloudSnapshotHashes(new Map());
    } else {
      const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
      lastAutoSyncKeyRef.current = `${ownerUid}::${sig}`;
    }

    setSnapshots(nextList);
    if (nextList.length === 0) {
      setActiveSnapshotId('');
      setBeforeSnapshotId('');
      setAfterSnapshotId('');
      setFilesModalOpen(false);
      return;
    }

    const baseline = findBaselineSnapshot(nextList) || nextList[0];
    const latest = nextList[nextList.length - 1];
    if (baseline && latest) {
      setBeforeSnapshotId(baseline.id);
      setAfterSnapshotId(latest.id);
      setActiveSnapshotId(latest.id);
    }

    const ok = await syncSnapshotsToCloud(nextList, ownerUid);
    if (!ok) lastAutoSyncKeyRef.current = '';
  };

  const handleDeleteSorterSnapshot = async (snapshotId: string) => {
    sorterDeletedIdsRef.current = Array.from(
      new Set([...sorterDeletedIdsRef.current, sanitizeFirestoreId(snapshotId)])
    );
    await deleteSorterSnapshotById(snapshotId);
    const nextList = sorterSnapshots.filter((s) => s.id !== snapshotId);
    const ownerUid = getEffectiveOwnerUid(sorterCloudOwnerUid);
    if (nextList.length === 0) {
      try {
        await clearCloudSorterSnapshots(panelId);
        setHasSorterCloudPanel(false);
      } catch (err) {
        console.warn('Erro ao limpar painel Sorter na nuvem:', err);
      }
      lastAutoSorterSyncKeyRef.current = '';
      setSorterCloudHashes(new Map());
    } else {
      const sig = nextList.map((s) => computeSorterSnapshotHash(s)).join('|');
      lastAutoSorterSyncKeyRef.current = `${ownerUid}::${sig}`;
    }

    setSorterSnapshots(nextList);
    if (nextList.length === 0) {
      setActiveSorterId('');
      setFilesModalOpen(false);
      return;
    }

    const latest = nextList[nextList.length - 1];
    if (latest) {
      setActiveSorterId((prev) =>
        nextList.some((s) => s.id === prev) ? prev : latest.id
      );
    }

    const ok = await syncSorterSnapshotsToCloud(nextList, ownerUid);
    if (!ok) lastAutoSorterSyncKeyRef.current = '';
  };

  const handleClearAll = async () => {
    if (!confirmClear) {
      setConfirmClear(true);
      setTimeout(() => setConfirmClear(false), 3500);
      return;
    }
    await clearAllSnapshots('picking');
    try {
      await clearCloudPanelSnapshots(panelId);
      setHasCloudPanel(false);
    } catch (err) {
      console.warn('Erro ao limpar histórico na nuvem:', err);
    }
    lastAutoSyncKeyRef.current = '';
    lastPublishedDatesRef.current = [];
    setCloudSnapshotHashes(new Map());
    setSnapshots([]);
    setActiveSnapshotId('');
    setBeforeSnapshotId('');
    setAfterSnapshotId('');
    setGlobalFilter(DEFAULT_GLOBAL_FILTER);
    setConfirmClear(false);
    setUploadNotice(null);
    setCloudError(null);
  };

  const handleClearAllSorter = async () => {
    if (!confirmClearSorter) {
      setConfirmClearSorter(true);
      setTimeout(() => setConfirmClearSorter(false), 3500);
      return;
    }
    await clearAllSorterSnapshots();
    try {
      await clearCloudSorterSnapshots(panelId);
      setHasSorterCloudPanel(false);
    } catch (err) {
      console.warn('Erro ao limpar histórico Sorter na nuvem:', err);
    }
    lastAutoSorterSyncKeyRef.current = '';
    setSorterCloudHashes(new Map());
    setSorterSnapshots([]);
    setActiveSorterId('');
    setConfirmClearSorter(false);
    setUploadNotice(null);
    setCloudError(null);
  };

  const handleDeleteGeneralStockFile = async (recordId: string) => {
    generalDeletedIdsRef.current = Array.from(
      new Set([...generalDeletedIdsRef.current, sanitizeFirestoreId(recordId)])
    );
    await deleteGeneralStockFileById(recordId);
    const nextList = generalStockFiles.filter((f) => f.id !== recordId);
    const ownerUid = getEffectiveOwnerUid(generalCloudOwnerUid);
    if (nextList.length === 0) {
      try {
        await clearCloudGeneralStockReports(panelId);
        if (!generalStockMapping) setHasGeneralCloudPanel(false);
      } catch (err) {
        console.warn('Erro ao limpar Estoque Geral na nuvem:', err);
      }
      lastAutoGeneralSyncKeyRef.current = '';
      setGeneralCloudHashes(new Map());
    } else {
      const sig = `${computeGeneralStockMappingHash(generalStockMapping)}::${nextList
        .map((r) => computeGeneralStockReportHash(r, generalStockMapping))
        .join('|')}`;
      lastAutoGeneralSyncKeyRef.current = `${ownerUid}::${sig}`;
    }

    setGeneralStockFiles(nextList);
    if (nextList.length === 0) {
      setActiveGeneralStockId('');
      setFilesModalOpen(false);
      return;
    }
    const latest = nextList[nextList.length - 1];
    if (latest) {
      setActiveGeneralStockId((prev) =>
        nextList.some((f) => f.id === prev) ? prev : latest.id
      );
    }

    const ok = await syncGeneralStockToCloud(
      nextList,
      generalStockMapping,
      ownerUid
    );
    if (!ok) lastAutoGeneralSyncKeyRef.current = '';
  };

  const handleClearAllGeneralStock = async () => {
    if (!confirmClearGeneralStock) {
      setConfirmClearGeneralStock(true);
      setTimeout(() => setConfirmClearGeneralStock(false), 3500);
      return;
    }
    await clearAllGeneralStockFiles();
    try {
      await clearCloudGeneralStockReports(panelId);
      if (!generalStockMapping) setHasGeneralCloudPanel(false);
    } catch (err) {
      console.warn('Erro ao limpar histórico Estoque Geral na nuvem:', err);
    }
    lastAutoGeneralSyncKeyRef.current = '';
    setGeneralCloudHashes(new Map());
    setGeneralStockFiles([]);
    setActiveGeneralStockId('');
    setConfirmClearGeneralStock(false);
    setUploadNotice(null);
    setCloudError(null);
  };

  const updateActiveSectorSnapshot = async (
    sector: 'recebimento' | 'expedicao',
    updater: (snap: SavedSnapshot) => SavedSnapshot
  ) => {
    const activeSnap =
      sector === 'recebimento' ? recDerived.activeSnapshot : expDerived.activeSnapshot;
    const list = sector === 'recebimento' ? recSnapshots : expSnapshots;
    if (!activeSnap) return;
    const updated = updater(activeSnap);
    const nextList = list.map((s) => (s.id === updated.id ? updated : s));
    const syncRef = sector === 'recebimento' ? lastAutoRecSyncKeyRef : lastAutoExpSyncKeyRef;
    const ownerUid = getEffectiveOwnerUid(
      sector === 'recebimento' ? recCloudOwnerUid : expCloudOwnerUid
    );
    const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
    syncRef.current = `${ownerUid}::${sig}`;
    if (sector === 'recebimento') setRecSnapshots(nextList);
    else setExpSnapshots(nextList);
    await saveSnapshot(updated, sector);
    const ok = await syncSectorSnapshotsToCloud(sector, nextList, ownerUid);
    if (!ok) syncRef.current = '';
  };

  const handleDeleteSectorSnapshot = async (
    sector: 'recebimento' | 'expedicao',
    snapshotId: string
  ) => {
    if (sector === 'recebimento') {
      recDeletedIdsRef.current = Array.from(
        new Set([...recDeletedIdsRef.current, sanitizeFirestoreId(snapshotId)])
      );
    } else {
      expDeletedIdsRef.current = Array.from(
        new Set([...expDeletedIdsRef.current, sanitizeFirestoreId(snapshotId)])
      );
    }
    await deleteSnapshotById(snapshotId, sector);
    const list = sector === 'recebimento' ? recSnapshots : expSnapshots;
    const nextList = deduplicateSnapshotsByReportDate(
      list.filter((s) => s.id !== snapshotId)
    );
    const syncRef = sector === 'recebimento' ? lastAutoRecSyncKeyRef : lastAutoExpSyncKeyRef;
    const ownerUid = getEffectiveOwnerUid(
      sector === 'recebimento' ? recCloudOwnerUid : expCloudOwnerUid
    );
    if (nextList.length === 0) {
      try {
        await clearCloudPanelSnapshots(getSectorCloudPanelId(panelId, sector));
        if (sector === 'recebimento') setHasRecCloudPanel(false);
        else setHasExpCloudPanel(false);
      } catch (err) {
        console.warn(`Erro ao limpar ${sector} na nuvem:`, err);
      }
      syncRef.current = '';
      if (sector === 'recebimento') setRecCloudHashes(new Map());
      else setExpCloudHashes(new Map());
    } else {
      const sig = nextList.map((s) => computePickingSnapshotHash(s)).join('|');
      syncRef.current = `${ownerUid}::${sig}`;
    }

    if (sector === 'recebimento') setRecSnapshots(nextList);
    else setExpSnapshots(nextList);

    if (nextList.length === 0) {
      if (sector === 'recebimento') {
        setRecActiveId('');
        setRecBeforeId('');
        setRecAfterId('');
      } else {
        setExpActiveId('');
        setExpBeforeId('');
        setExpAfterId('');
      }
      setFilesModalOpen(false);
      return;
    }

    const baseline = findBaselineSnapshot(nextList) || nextList[0];
    const latest = nextList[nextList.length - 1];
    if (baseline && latest) {
      if (sector === 'recebimento') {
        setRecBeforeId(baseline.id);
        setRecAfterId(latest.id);
        setRecActiveId((prev) =>
          nextList.some((s) => s.id === prev) ? prev : latest.id
        );
      } else {
        setExpBeforeId(baseline.id);
        setExpAfterId(latest.id);
        setExpActiveId((prev) =>
          nextList.some((s) => s.id === prev) ? prev : latest.id
        );
      }
    }

    const ok = await syncSectorSnapshotsToCloud(sector, nextList, ownerUid);
    if (!ok) syncRef.current = '';
  };

  const handleClearAllSector = async (sector: 'recebimento' | 'expedicao') => {
    const confirmed = sector === 'recebimento' ? confirmClearRec : confirmClearExp;
    const setConfirm =
      sector === 'recebimento' ? setConfirmClearRec : setConfirmClearExp;
    if (!confirmed) {
      setConfirm(true);
      setTimeout(() => setConfirm(false), 3500);
      return;
    }
    await clearAllSnapshots(sector);
    try {
      await clearCloudPanelSnapshots(getSectorCloudPanelId(panelId, sector));
      if (sector === 'recebimento') setHasRecCloudPanel(false);
      else setHasExpCloudPanel(false);
    } catch (err) {
      console.warn(`Erro ao limpar histórico ${sector} na nuvem:`, err);
    }
    if (sector === 'recebimento') {
      lastAutoRecSyncKeyRef.current = '';
      setRecCloudHashes(new Map());
      setRecSnapshots([]);
      setRecActiveId('');
      setRecBeforeId('');
      setRecAfterId('');
      setRecFilter(DEFAULT_GLOBAL_FILTER);
      setConfirmClearRec(false);
    } else {
      lastAutoExpSyncKeyRef.current = '';
      setExpCloudHashes(new Map());
      setExpSnapshots([]);
      setExpActiveId('');
      setExpBeforeId('');
      setExpAfterId('');
      setExpFilter(DEFAULT_GLOBAL_FILTER);
      setConfirmClearExp(false);
    }
    setUploadNotice(null);
    setCloudError(null);
  };

  const handleSheetChange = (idx: number) => {
    if (activeModuleTab === 'estoque_geral') {
      if (!activeGeneralStockFile) return;
      const updated: GeneralStockFileRecord = {
        ...activeGeneralStockFile,
        selectedSheetIndex: idx,
      };
      const nextList = generalStockFiles.map((f) =>
        f.id === updated.id ? updated : f
      );
      const ownerUid = getEffectiveOwnerUid(generalCloudOwnerUid);
      const sig = `${computeGeneralStockMappingHash(generalStockMapping)}::${nextList
        .map((r) => computeGeneralStockReportHash(r, generalStockMapping))
        .join('|')}`;
      lastAutoGeneralSyncKeyRef.current = `${ownerUid}::${sig}`;
      setGeneralStockFiles(nextList);
      void saveGeneralStockFile(updated);
      void syncGeneralStockToCloud(nextList, generalStockMapping, ownerUid);
      return;
    }

    if (activeModuleTab === 'sorter') {
      if (!activeSorterSnapshot) return;
      const sheet = activeSorterSnapshot.workbook.sheets[idx];
      const detected = detectDefaultSorterCriteria(sheet);
      const ext = sheet ? extractSorterRawRows(sheet, detected) : null;
      void updateActiveSorterSnapshot((s) => ({
        ...s,
        selectedSheetIndex: idx,
        criteria: detected,
        maxFileTimestampMs: ext?.maxFileTimestampMs ?? s.maxFileTimestampMs,
      }));
      return;
    }

    if (activeModuleTab === 'recebimento') {
      if (!recDerived.activeSnapshot) return;
      const sheet = recDerived.activeSnapshot.workbook.sheets[idx];
      const nextCriteria: CriteriaConfig = {
        ...DEFAULT_CRITERIA,
        ...recDerived.activeSnapshot.criteria,
        positionColLetter: 'C',
        quantityColLetter: 'L',
        dateColLetter: 'S',
        positionMatchMode: 'recebimento',
        hasHeaderRow: sheet
          ? sheet.hasDetectedHeader
          : recDerived.activeSnapshot.criteria.hasHeaderRow,
      };
      void updateActiveSectorSnapshot('recebimento', (s) => ({
        ...s,
        selectedSheetIndex: idx,
        criteria: nextCriteria,
      }));
      return;
    }

    if (activeModuleTab === 'expedicao') {
      if (!expDerived.activeSnapshot) return;
      const sheet = expDerived.activeSnapshot.workbook.sheets[idx];
      const detected = sheet
        ? detectDefaultSectorCriteria(sheet, expDerived.activeSnapshot.criteria)
        : expDerived.activeSnapshot.criteria;
      void updateActiveSectorSnapshot('expedicao', (s) => ({
        ...s,
        selectedSheetIndex: idx,
        criteria: detected,
      }));
      return;
    }

    if (!activeSnapshot) return;
    const sheet = activeSnapshot.workbook.sheets[idx];
    const nextCriteria: CriteriaConfig = {
      ...activeSnapshot.criteria,
      hasHeaderRow: sheet ? sheet.hasDetectedHeader : activeSnapshot.criteria.hasHeaderRow,
    };
    void updateActiveSnapshot((s) => ({
      ...s,
      selectedSheetIndex: idx,
      criteria: nextCriteria,
    }));
  };

  const canExportActiveTab = useMemo(() => {
    if (activeModuleTab === 'estoque_geral') {
      return Boolean(activeGeneralStockFile || generalStockMapping);
    }
    if (activeModuleTab === 'inventario') return Boolean(filteredExtraction || overviewExtraction);
    if (activeModuleTab === 'sorter') return Boolean(activeSorterSnapshot);
    if (activeModuleTab === 'recebimento') {
      return Boolean(recDerived.filteredExtraction || recDerived.extraction);
    }
    if (activeModuleTab === 'expedicao') {
      return Boolean(
        getExpedicaoSummaryFromSnapshot(expDerived.activeSnapshot) ||
          expDerived.filteredExtraction ||
          expDerived.extraction
      );
    }
    return false;
  }, [
    activeModuleTab,
    activeGeneralStockFile,
    generalStockMapping,
    filteredExtraction,
    overviewExtraction,
    activeSorterSnapshot,
    recDerived.filteredExtraction,
    recDerived.extraction,
    expDerived.activeSnapshot,
    expDerived.filteredExtraction,
    expDerived.extraction,
  ]);

  const handleExportActiveTabExcel = () => {
    if (activeModuleTab === 'estoque_geral') {
      if (activeGeneralStockFile) {
        const analytics = extractGeneralStockReportAnalytics(
          activeGeneralStockFile,
          generalStockMapping
        );
        exportGeneralStockTabToExcel(
          analytics,
          activeGeneralStockFile.label,
          generalStockMapping
        );
        return;
      }
      if (generalStockMapping) {
        exportGeneralStockMappingToExcel(generalStockMapping);
        return;
      }
    }

    if (activeModuleTab === 'inventario') {
      const src = filteredExtraction || overviewExtraction;
      if (!src) return;

      // Cruza referência ILPN (Coluna E) e PLT (Coluna P) com Estoque Geral para preencher Commodities (G) e Departamento (K)
      const extByIlpn = new Map<string, { comms: Set<string>; depts: Set<string> }>();
      const extByPlt = new Map<string, { comms: Set<string>; depts: Set<string> }>();
      const addExt = (
        map: Map<string, { comms: Set<string>; depts: Set<string> }>,
        rawKey: string | undefined,
        rawComm: string | undefined,
        rawDept: string | undefined,
        allowNumericAlias: boolean
      ) => {
        const key = (rawKey || '').trim().toUpperCase();
        if (!key || key === '-' || key === '—') return;
        const comms = (rawComm || '')
          .split(/\s*\/\s*|\n/)
          .map((s) => s.trim())
          .filter((s) => s && s !== '-' && s !== '—');
        const depts = (rawDept || '')
          .split(/\s*\/\s*|\n/)
          .map((s) => s.trim())
          .filter((s) => s && s !== '-' && s !== '—');
        if (comms.length === 0 && depts.length === 0) return;
        const put = (k: string) => {
          let e = map.get(k);
          if (!e) {
            e = { comms: new Set(), depts: new Set() };
            map.set(k, e);
          }
          for (const c of comms) e.comms.add(c);
          for (const d of depts) e.depts.add(d);
        };
        put(key);
        if (allowNumericAlias && /^0+\d+$/.test(key)) {
          const stripped = key.replace(/^0+/, '');
          if (stripped && stripped !== key) put(stripped);
        }
      };

      for (const rep of [...generalStockFiles].reverse()) {
        if (rep.pltIlpnPacked) {
          for (const line of rep.pltIlpnPacked.split('\n')) {
            if (!line) continue;
            const parts = line.split('\t');
            if (parts.length < 9) continue;
            addExt(extByIlpn, parts[4], parts[8], parts[9], true);
            addExt(extByPlt, parts[3], parts[8], parts[9], false);
          }
        }
        const sh = rep.workbook?.sheets[rep.selectedSheetIndex ?? 0] || rep.workbook?.sheets[0];
        if (sh?.rows && sh.rows.length > 1) {
          const startIdx = sh.hasDetectedHeader ? 1 : 0;
          for (let i = startIdx; i < sh.rows.length; i++) {
            const row = sh.rows[i];
            if (!row) continue;
            const ilpnVal = (row[4]?.formatted || String(row[4]?.raw ?? '')).trim();
            const pltVal = (row[15]?.formatted || String(row[15]?.raw ?? '')).trim();
            const commVal = (row[6]?.formatted || String(row[6]?.raw ?? '')).trim();
            const deptVal = (row[10]?.formatted || String(row[10]?.raw ?? '')).trim();
            if (commVal || deptVal) {
              addExt(extByIlpn, ilpnVal, commVal, deptVal, true);
              addExt(extByPlt, pltVal, commVal, deptVal, false);
            }
          }
        }
      }

      const enrichedRecords =
        extByIlpn.size > 0 || extByPlt.size > 0
          ? src.records.map((rec) => {
              if (rec.commodity && rec.department) return rec;
              const ilpnKey = (rec.ilpn || '').trim().toUpperCase();
              const pltKey = (rec.plt || '').trim().toUpperCase();
              const ilpnMatch =
                (ilpnKey ? extByIlpn.get(ilpnKey) : undefined) ||
                (ilpnKey && /^0+\d+$/.test(ilpnKey)
                  ? extByIlpn.get(ilpnKey.replace(/^0+/, ''))
                  : undefined);
              const pltMatch = pltKey ? extByPlt.get(pltKey) : undefined;
              const comm =
                rec.commodity ||
                (ilpnMatch && ilpnMatch.comms.size > 0
                  ? Array.from(ilpnMatch.comms).join(' / ')
                  : undefined) ||
                (pltMatch && pltMatch.comms.size > 0
                  ? Array.from(pltMatch.comms).join(' / ')
                  : undefined);
              const dept =
                rec.department ||
                (ilpnMatch && ilpnMatch.depts.size > 0
                  ? Array.from(ilpnMatch.depts).join(' / ')
                  : undefined) ||
                (pltMatch && pltMatch.depts.size > 0
                  ? Array.from(pltMatch.depts).join(' / ')
                  : undefined);
              if (comm === rec.commodity && dept === rec.department) return rec;
              return { ...rec, commodity: comm, department: dept };
            })
          : src.records;

      exportTransientTabToExcel({
        tabTitle: 'Picking',
        filePrefix: 'picking',
        records: enrichedRecords,
        snapshotLabel: activeSnapshot?.label || 'picking',
        includePickingFamilies: true,
      });
      return;
    }

    if (activeModuleTab === 'sorter' && activeSorterSnapshot) {
      const analytics = extractSorterAnalytics(activeSorterSnapshot, {
        selectedDateKeys: sorterDateKeys,
        selectedSorter: sorterFilter,
      });
      exportSorterTabToExcel(analytics, activeSorterSnapshot.label);
      return;
    }

    if (activeModuleTab === 'recebimento') {
      const src = recDerived.filteredExtraction || recDerived.extraction;
      if (!src) return;
      exportRecebimentoTabToExcel(
        src.records,
        recDerived.activeSnapshot?.label || 'recebimento'
      );
      return;
    }

    if (activeModuleTab === 'expedicao') {
      const expSummary = getExpedicaoSummaryFromSnapshot(expDerived.activeSnapshot);
      if (expSummary) {
        const expReportDateIso = expDerived.activeSnapshot
          ? getSnapshotReportDateKey(expDerived.activeSnapshot)
          : undefined;
        if (expSection === 'destinos') {
          void exportExpedicaoDestinosToExcel(
            expSummary,
            expDerived.activeSnapshot?.label || 'expedicao',
            expDestinoMapping,
            { reportDateIso: expReportDateIso }
          );
          return;
        }
        void exportExpedicaoToExcel(
          expSummary,
          expDerived.activeSnapshot?.label || 'expedicao',
          undefined,
          undefined,
          { reportDateIso: expReportDateIso }
        );
        return;
      }
      const src = expDerived.filteredExtraction || expDerived.extraction;
      if (!src) return;
      exportTransientTabToExcel({
        tabTitle: 'Expedição',
        filePrefix: 'expedicao',
        records: src.records,
        snapshotLabel: expDerived.activeSnapshot?.label || 'expedicao',
        includePickingFamilies: false,
      });
    }
  };

  const handleSaveExpDestinoMapping = async (mapping: ExpedicaoDestinoMappingConfig) => {
    expDestinoDeParaSigRef.current = buildExpDestinoSig(mapping);
    setExpDestinoMapping(mapping);
    await saveCloudExpedicaoDestinoMapping(mapping, currentUser?.uid || 'panel_admin');
    setUploadNotice(
      `De/Para "${mapping.fileName}" salvo (${mapping.rules.length.toLocaleString('pt-BR')} regras) e atualizado automaticamente.`
    );
    setTimeout(() => setUploadNotice(null), 3500);
  };

  const handleClearExpDestinoMapping = async () => {
    expDestinoDeParaSigRef.current = 'EMPTY';
    setExpDestinoMapping(null);
    await clearCloudExpedicaoDestinoMapping(currentUser?.uid || 'panel_admin');
    setUploadNotice('De/Para de Destinos removido e atualizado automaticamente.');
    setTimeout(() => setUploadNotice(null), 3000);
  };

  const handleShare = async () => {
    if (
      generalStockFiles.length === 0 &&
      !generalStockMapping &&
      snapshots.length === 0 &&
      sorterSnapshots.length === 0 &&
      recSnapshots.length === 0 &&
      expSnapshots.length === 0
    ) {
      return;
    }
    setCloudError(null);
    lastAutoSyncKeyRef.current = '';
    lastAutoSorterSyncKeyRef.current = '';
    lastAutoGeneralSyncKeyRef.current = '';
    lastAutoRecSyncKeyRef.current = '';
    lastAutoExpSyncKeyRef.current = '';
    lastAutoC1SyncKeyRef.current = '';

    let publishedNow = false;
    const generalNeedsSync =
      needsGeneralCloudPublish ||
      ((generalStockFiles.some((f) => !isDemoId(f.id)) || Boolean(generalStockMapping)) &&
        generalCloudHashes.size === 0 &&
        !generalCloudMappingHash);
    const pickingNeedsSync =
      needsCloudPublish ||
      (snapshots.some((s) => !isDemoId(s.id)) && cloudSnapshotHashes.size === 0);
    const sorterNeedsSync =
      needsSorterCloudPublish ||
      (sorterSnapshots.some((s) => !isDemoId(s.id)) && sorterCloudHashes.size === 0);
    const recNeedsSync =
      needsRecCloudPublish ||
      (recSnapshots.some((s) => !isDemoId(s.id)) && recCloudHashes.size === 0);
    const expNeedsSync =
      needsExpCloudPublish ||
      (expSnapshots.some((s) => !isDemoId(s.id)) && expCloudHashes.size === 0);
    const c1NeedsSync =
      needsC1KardexPublish ||
      (c1KardexFiles.length > 0 && snapshots.some((s) => !isDemoId(s.id)) && !cloudC1KardexSig);

    if (!isFirestoreQuotaExceeded()) {
      if (generalNeedsSync && (generalStockFiles.some((f) => !isDemoId(f.id)) || generalStockMapping)) {
        const okGeneral = await syncGeneralStockToCloud(
          generalStockFiles,
          generalStockMapping,
          getEffectiveOwnerUid(generalCloudOwnerUid)
        );
        if (!okGeneral) return;
        publishedNow = true;
      }
      if (pickingNeedsSync && snapshots.some((s) => !isDemoId(s.id))) {
        const okPicking = await syncSnapshotsToCloud(
          snapshots,
          getEffectiveOwnerUid(cloudPanelOwnerUid)
        );
        if (!okPicking) return;
        publishedNow = true;
      }
      if (c1NeedsSync && c1KardexFiles.length > 0 && snapshots.some((s) => !isDemoId(s.id))) {
        await syncC1KardexToCloud(
          snapshots,
          c1KardexFiles,
          generalStockFiles,
          getEffectiveOwnerUid(cloudPanelOwnerUid)
        );
        publishedNow = true;
      }
      if (sorterNeedsSync && sorterSnapshots.some((s) => !isDemoId(s.id))) {
        const okSorter = await syncSorterSnapshotsToCloud(
          sorterSnapshots,
          getEffectiveOwnerUid(sorterCloudOwnerUid)
        );
        if (!okSorter) return;
        publishedNow = true;
      }
      if (recNeedsSync && recSnapshots.some((s) => !isDemoId(s.id))) {
        const okRec = await syncSectorSnapshotsToCloud(
          'recebimento',
          recSnapshots,
          getEffectiveOwnerUid(recCloudOwnerUid)
        );
        if (!okRec) return;
        publishedNow = true;
      }
      if (expNeedsSync && expSnapshots.some((s) => !isDemoId(s.id))) {
        const okExp = await syncSectorSnapshotsToCloud(
          'expedicao',
          expSnapshots,
          getEffectiveOwnerUid(expCloudOwnerUid)
        );
        if (!okExp) return;
        publishedNow = true;
      }
    }

    const shareUrl = buildShareUrl(panelId, true);
    setLastShareUrl(shareUrl);

    let copied = false;
    try {
      await navigator.clipboard.writeText(shareUrl);
      copied = true;
    } catch {
      try {
        const ta = document.createElement('textarea');
        ta.value = shareUrl;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.focus();
        ta.select();
        copied = document.execCommand('copy');
        document.body.removeChild(ta);
      } catch {
        copied = false;
      }
    }

    setShareCopied(copied);
    if (copied) {
      setTimeout(() => setShareCopied(false), 2600);
    }

    setUploadNotice(
      publishedNow
        ? 'Dados atualizados e link compartilhado copiado!'
        : 'Link compartilhado copiado!'
    );
    setTimeout(() => setUploadNotice(null), 3000);
  };

  return (
    <div className="min-h-screen bg-[#050709] text-slate-100 flex">
      {/* Hidden multi-file input */}
      <input
        id="hidden-workbook-upload"
        name="workbookFiles"
        aria-label="Selecionar planilhas para upload"
        ref={fileInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.csv,.tsv,.txt,.xml,.html"
        onChange={(e) => {
          const files = Array.from(e.target.files || []);
          if (files.length > 0) handleFilesSelected(files);
          e.target.value = '';
        }}
        className="hidden"
      />

      {/* Mobile Sidebar Backdrop */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-40 bg-black/70 backdrop-blur-xs lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      {/* Left Sidebar — Deep Obsidian Executive Canvas matching JOEL Login Theme */}
      <aside
        className={`fixed inset-y-0 left-0 z-50 flex w-64 flex-col border-r border-white/[0.08] bg-[#070A0F] text-slate-200 transition-transform lg:translate-x-0 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        {/* Brand Header (Preserves C&A scalloped seal logo) */}
        <div className="flex items-center justify-between gap-2 px-5 pt-6 pb-7">
          <div className="flex min-w-0 items-center gap-3">
            <CeaSymbolBadge transparentBg sizeClass="h-11 w-[52px]" />
            <div className="min-w-0 font-serif text-[14px] font-bold leading-tight tracking-tight text-[#DFC48F]">
              POSIÇÕES
              <br />
              <span className="text-slate-100">TRANSITÓRIAS</span>
            </div>
          </div>

          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            className="rounded-md p-1.5 text-slate-400 hover:bg-white/[0.06] hover:text-white lg:hidden shrink-0"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Navigation Links: ESTOQUE GERAL (Principal) + PICKING, SORTER, RECEBIMENTO, EXPEDIÇÃO */}
        <nav className="flex-1 space-y-1.5 overflow-y-auto px-3">
          {/* ESTOQUE GERAL — Aba Principal + Sub-abas */}
          <div className="space-y-1">
            <div
              className={`flex w-full items-center justify-between rounded-xl transition-all ${
                activeModuleTab === 'estoque_geral'
                  ? 'border border-[#DFC48F]/35 bg-gradient-to-r from-[#DFC48F]/[0.13] via-[#121620]/90 to-[#56D0E8]/[0.07] text-[#F3E1B9] shadow-[0_0_20px_rgba(223,196,143,0.08)]'
                  : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
              }`}
            >
              <button
                type="button"
                onClick={() => {
                  setActiveModuleTab('estoque_geral');
                  setMobileMenuOpen(false);
                }}
                className="flex flex-1 items-center gap-2.5 px-3.5 py-2.5 text-left font-mono text-[11px] font-bold tracking-wider whitespace-nowrap min-w-0"
              >
                <LayoutGrid
                  className={`h-4 w-4 shrink-0 ${
                    activeModuleTab === 'estoque_geral' ? 'text-[#DFC48F]' : ''
                  }`}
                />
                <span>ESTOQUE GERAL</span>
              </button>
              <button
                type="button"
                aria-expanded={generalExpanded}
                aria-label="Expandir subabas de ESTOQUE GERAL"
                onClick={() => setGeneralExpanded((prev) => !prev)}
                className="mr-1.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-white/[0.07] hover:text-[#DFC48F]"
              >
                <ChevronDown
                  className={`h-3.5 w-3.5 transition-transform ${
                    generalExpanded ? 'rotate-0' : '-rotate-90'
                  }`}
                />
              </button>
            </div>

            {generalExpanded && (
              <div className="ml-3 space-y-1 border-l border-[#DFC48F]/20 pl-2.5">
                <button
                  type="button"
                  disabled={generalStockFiles.length === 0 && !generalStockMapping}
                  onClick={() => {
                    setActiveModuleTab('estoque_geral');
                    setGeneralSection('overview');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    generalStockFiles.length === 0 && !generalStockMapping
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'estoque_geral' && generalSection === 'overview'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <Boxes className="h-3.5 w-3.5 shrink-0" />
                  <span>VISÃO GERAL</span>
                </button>

                <button
                  type="button"
                  disabled={generalStockFiles.length === 0}
                  onClick={() => {
                    setActiveModuleTab('estoque_geral');
                    setGeneralSection('history');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all ${
                    generalStockFiles.length === 0
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'estoque_geral' && generalSection === 'history'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <History className="h-3.5 w-3.5 shrink-0" />
                  <span className="leading-tight">
                    HISTÓRICO E<br />
                    COMPARATIVO
                  </span>
                </button>
              </div>
            )}
          </div>

          <div className="my-2 border-t border-white/[0.07]" />

          {/* PICKING Parent Tab */}
          <div className="space-y-1">
            <div
              className={`flex w-full items-center justify-between rounded-xl transition-all ${
                activeModuleTab === 'inventario'
                  ? 'border border-[#DFC48F]/35 bg-gradient-to-r from-[#DFC48F]/[0.13] via-[#121620]/90 to-[#56D0E8]/[0.07] text-[#F3E1B9] shadow-[0_0_20px_rgba(223,196,143,0.08)]'
                  : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
              }`}
            >
              <button
                type="button"
                onClick={() => {
                  setActiveModuleTab('inventario');
                  setMobileMenuOpen(false);
                }}
                className="flex flex-1 items-center gap-2.5 px-3.5 py-2.5 text-left font-mono text-[11px] font-bold tracking-wider leading-tight min-w-0"
              >
                <Layers
                  className={`h-4 w-4 shrink-0 ${
                    activeModuleTab === 'inventario' ? 'text-[#DFC48F]' : ''
                  }`}
                />
                <span>PICKING</span>
              </button>
              <button
                type="button"
                aria-expanded={inventoryExpanded}
                aria-label="Expandir subabas de PICKING"
                onClick={() => setInventoryExpanded((prev) => !prev)}
                className="mr-1.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-white/[0.07] hover:text-[#DFC48F]"
              >
                <ChevronDown
                  className={`h-3.5 w-3.5 transition-transform ${
                    inventoryExpanded ? 'rotate-0' : '-rotate-90'
                  }`}
                />
              </button>
            </div>

            {/* Sub-abas de INVENTÁRIO */}
            {inventoryExpanded && (
              <div className="ml-3 space-y-1 border-l border-[#DFC48F]/20 pl-2.5">
                <button
                  type="button"
                  disabled={!activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('inventario');
                    setMainSection('overview');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'inventario' && mainSection === 'overview'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <Boxes className="h-3.5 w-3.5 shrink-0" />
                  <span>VISÃO GERAL</span>
                </button>

                <button
                  type="button"
                  disabled={!activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('inventario');
                    setMainSection('recovered');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all ${
                    !activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'inventario' && mainSection === 'recovered'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <PackageCheck className="h-3.5 w-3.5 shrink-0" />
                  <span className="leading-tight">
                    RECUPERADOS E<br />
                    PENDENTES
                  </span>
                </button>
              </div>
            )}
          </div>

          <div className="my-2 border-t border-white/[0.07]" />

          {/* SORTER Parent Tab + Sub-tabs */}
          <div className="space-y-1">
            <div
              className={`flex w-full items-center justify-between rounded-xl transition-all ${
                activeModuleTab === 'sorter'
                  ? 'border border-[#DFC48F]/35 bg-gradient-to-r from-[#DFC48F]/[0.13] via-[#121620]/90 to-[#56D0E8]/[0.07] text-[#F3E1B9] shadow-[0_0_20px_rgba(223,196,143,0.08)]'
                  : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
              }`}
            >
              <button
                type="button"
                onClick={() => {
                  setActiveModuleTab('sorter');
                  setMobileMenuOpen(false);
                }}
                className="flex flex-1 items-center gap-2.5 px-3.5 py-2.5 text-left font-mono text-[11px] font-bold tracking-wider min-w-0"
              >
                <Workflow
                  className={`h-4 w-4 shrink-0 ${
                    activeModuleTab === 'sorter' ? 'text-[#DFC48F]' : ''
                  }`}
                />
                <span>SORTER</span>
              </button>
              <button
                type="button"
                aria-expanded={sorterExpanded}
                aria-label="Expandir subabas de SORTER"
                onClick={() => setSorterExpanded((prev) => !prev)}
                className="mr-1.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-white/[0.07] hover:text-[#DFC48F]"
              >
                <ChevronDown
                  className={`h-3.5 w-3.5 transition-transform ${
                    sorterExpanded ? 'rotate-0' : '-rotate-90'
                  }`}
                />
              </button>
            </div>

            {sorterExpanded && (
              <div className="ml-3 space-y-1 border-l border-[#DFC48F]/20 pl-2.5">
                <button
                  type="button"
                  disabled={!activeSorterSnapshot}
                  onClick={() => {
                    setActiveModuleTab('sorter');
                    setSorterSection('overview');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !activeSorterSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'sorter' && sorterSection === 'overview'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <Boxes className="h-3.5 w-3.5 shrink-0" />
                  <span>VISÃO GERAL</span>
                </button>

                <button
                  type="button"
                  disabled={!activeSorterSnapshot}
                  onClick={() => {
                    setActiveModuleTab('sorter');
                    setSorterSection('detailed');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !activeSorterSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'sorter' && sorterSection === 'detailed'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                  <span>VISÃO DETALHADA</span>
                </button>

                <button
                  type="button"
                  disabled={!activeSorterSnapshot}
                  onClick={() => {
                    setActiveModuleTab('sorter');
                    setSorterSection('history');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all ${
                    !activeSorterSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'sorter' && sorterSection === 'history'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <History className="h-3.5 w-3.5 shrink-0" />
                  <span className="leading-tight">
                    HISTÓRICO E<br />
                    COMPARATIVO
                  </span>
                </button>
              </div>
            )}
          </div>

          <div className="my-2 border-t border-white/[0.07]" />

          {/* RECEBIMENTO Direct Tab (Visão Simplificada: L, M, N + Prazos) */}
          <button
            type="button"
            onClick={() => {
              setActiveModuleTab('recebimento');
              setMobileMenuOpen(false);
            }}
            className={`flex w-full items-center gap-2.5 rounded-xl px-3.5 py-2.5 text-left font-mono text-[11px] font-bold tracking-wider transition-all ${
              activeModuleTab === 'recebimento'
                ? 'border border-[#DFC48F]/35 bg-gradient-to-r from-[#DFC48F]/[0.13] via-[#121620]/90 to-[#56D0E8]/[0.07] text-[#F3E1B9] shadow-[0_0_20px_rgba(223,196,143,0.08)]'
                : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
            }`}
          >
            <Inbox
              className={`h-4 w-4 shrink-0 ${
                activeModuleTab === 'recebimento' ? 'text-[#DFC48F]' : ''
              }`}
            />
            <span>RECEBIMENTO</span>
          </button>

          <div className="my-2 border-t border-white/[0.07]" />

          {/* EXPEDIÇÃO Parent Tab + Sub-tabs */}
          <div className="space-y-1">
            <div
              className={`flex w-full items-center justify-between rounded-xl transition-all ${
                activeModuleTab === 'expedicao'
                  ? 'border border-[#DFC48F]/35 bg-gradient-to-r from-[#DFC48F]/[0.13] via-[#121620]/90 to-[#56D0E8]/[0.07] text-[#F3E1B9] shadow-[0_0_20px_rgba(223,196,143,0.08)]'
                  : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
              }`}
            >
              <button
                type="button"
                onClick={() => {
                  setActiveModuleTab('expedicao');
                  setMobileMenuOpen(false);
                }}
                className="flex flex-1 items-center gap-2.5 px-3.5 py-2.5 text-left font-mono text-[11px] font-bold tracking-wider min-w-0"
              >
                <Truck
                  className={`h-4 w-4 shrink-0 ${
                    activeModuleTab === 'expedicao' ? 'text-[#DFC48F]' : ''
                  }`}
                />
                <span>EXPEDIÇÃO</span>
              </button>
              <button
                type="button"
                aria-expanded={expExpanded}
                aria-label="Expandir subabas de EXPEDIÇÃO"
                onClick={() => setExpExpanded((prev) => !prev)}
                className="mr-1.5 flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-500 transition-colors hover:bg-white/[0.07] hover:text-[#DFC48F]"
              >
                <ChevronDown
                  className={`h-3.5 w-3.5 transition-transform ${
                    expExpanded ? 'rotate-0' : '-rotate-90'
                  }`}
                />
              </button>
            </div>

            {expExpanded && (
              <div className="ml-3 space-y-1 border-l border-[#DFC48F]/20 pl-2.5">
                <button
                  type="button"
                  disabled={!expDerived.activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('expedicao');
                    setExpSection('overview');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !expDerived.activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'expedicao' && expSection === 'overview'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <Boxes className="h-3.5 w-3.5 shrink-0" />
                  <span>VISÃO GERAL</span>
                </button>

                <button
                  type="button"
                  disabled={!expDerived.activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('expedicao');
                    setExpSection('comparativo');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !expDerived.activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'expedicao' && expSection === 'comparativo'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <Layers className="h-3.5 w-3.5 shrink-0" />
                  <span>COMPARATIVO</span>
                </button>

                <button
                  type="button"
                  disabled={!expDerived.activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('expedicao');
                    setExpSection('destinos');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !expDerived.activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'expedicao' && expSection === 'destinos'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <MapPin className="h-3.5 w-3.5 shrink-0" />
                  <span>DESTINOS</span>
                </button>

                <button
                  type="button"
                  disabled={!expDerived.activeSnapshot}
                  onClick={() => {
                    setActiveModuleTab('expedicao');
                    setExpSection('recovered');
                    setMobileMenuOpen(false);
                  }}
                  className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left font-mono text-[10.5px] font-medium tracking-wider transition-all whitespace-nowrap shrink-0 ${
                    !expDerived.activeSnapshot
                      ? 'cursor-not-allowed text-slate-600'
                      : activeModuleTab === 'expedicao' && expSection === 'recovered'
                        ? 'border border-[#DFC48F]/25 bg-white/[0.06] text-[#F3E1B9]'
                        : 'text-slate-400 hover:bg-white/[0.04] hover:text-slate-100'
                  }`}
                >
                  <History className="h-3.5 w-3.5 shrink-0" />
                  <span>HISTÓRICO</span>
                </button>
              </div>
            )}
          </div>
        </nav>

        {/* Minimal Clean Footer — Management controls */}
        <div className="space-y-2 border-t border-white/[0.08] px-4 py-3.5">
          {canManageFiles &&
            (activeModuleTab === 'estoque_geral' ? (
              generalStockFiles.length > 0 ? (
                <button
                  type="button"
                  onClick={handleClearAllGeneralStock}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg py-2 text-xs font-medium text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-[#F3E1B9]"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  {confirmClearGeneralStock ? 'Confirmar limpeza?' : 'Limpar relatórios CDA'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => {
                    generalUploadIntentRef.current = 'auto';
                    fileInputRef.current?.click();
                  }}
                  className="flex w-full items-center justify-center gap-2 rounded-lg border border-white/[0.12] bg-[#0D1118] px-3 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.06] hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
                >
                  <Paperclip className="h-3.5 w-3.5 text-[#DFC48F]" />
                  Anexar Planilha Geral
                </button>
              )
            ) : activeModuleTab === 'sorter' ? (
              sorterSnapshots.length > 0 ? (
                <button
                  type="button"
                  onClick={handleClearAllSorter}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg py-2 text-xs font-medium text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-[#F3E1B9]"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  {confirmClearSorter ? 'Confirmar limpeza Sorter?' : 'Limpar histórico Sorter'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex w-full items-center justify-center gap-2 rounded-lg border border-white/[0.12] bg-[#0D1118] px-3 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.06] hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
                >
                  <Paperclip className="h-3.5 w-3.5 text-[#DFC48F]" />
                  Anexar Planilha Sorter
                </button>
              )
            ) : activeModuleTab === 'recebimento' ? (
              recSnapshots.length > 0 ? (
                <button
                  type="button"
                  onClick={() => void handleClearAllSector('recebimento')}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg py-2 text-xs font-medium text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-[#F3E1B9]"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  {confirmClearRec ? 'Confirmar limpeza?' : 'Limpar Recebimento'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex w-full items-center justify-center gap-2 rounded-lg border border-white/[0.12] bg-[#0D1118] px-3 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.06] hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
                >
                  <Paperclip className="h-3.5 w-3.5 text-[#DFC48F]" />
                  Anexar Planilha Recebimento
                </button>
              )
            ) : activeModuleTab === 'expedicao' ? (
              expSnapshots.length > 0 ? (
                <button
                  type="button"
                  onClick={() => void handleClearAllSector('expedicao')}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg py-2 text-xs font-medium text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-[#F3E1B9]"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  {confirmClearExp ? 'Confirmar limpeza?' : 'Limpar Expedição'}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex w-full items-center justify-center gap-2 rounded-lg border border-white/[0.12] bg-[#0D1118] px-3 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.06] hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
                >
                  <Paperclip className="h-3.5 w-3.5 text-[#DFC48F]" />
                  Anexar Planilha Expedição
                </button>
              )
            ) : snapshots.length > 0 ? (
              <button
                type="button"
                onClick={handleClearAll}
                className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg py-2 text-xs font-medium text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-[#F3E1B9]"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                {confirmClear ? 'Confirmar limpeza?' : 'Limpar histórico'}
              </button>
            ) : (
              <button
                type="button"
                onClick={downloadTemplateXlsx}
                className="flex w-full items-center justify-center gap-2 rounded-lg border border-white/[0.12] bg-[#0D1118] px-3 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.06] hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5 text-[#DFC48F]" />
                Baixar Modelo (.xlsx)
              </button>
            ))}

        </div>
      </aside>

      {/* Main Dark Content Pane — Unified JOEL Obsidian Gold-Cyan Theme + Shared Ambient Watermark */}
      <div
        className="relative flex min-w-0 flex-1 flex-col overflow-x-hidden lg:pl-64"
        style={
          {
            backgroundImage: monthlyTheme.radialBackground,
            '--beam-color-1': monthlyTheme.beamColor1,
            '--beam-color-2': monthlyTheme.beamColor2,
            '--beam-color-3': monthlyTheme.beamColor3 ?? monthlyTheme.beamColor1,
            '--beam-color-4': monthlyTheme.beamColor4 ?? monthlyTheme.beamColor2,
          } as React.CSSProperties
        }
      >
        {/* Subtle concentric rings matching the JOEL access screen */}
        <svg
          aria-hidden="true"
          className="pointer-events-none fixed inset-0 left-0 lg:left-64 z-0 h-full w-full"
          viewBox="0 0 1440 900"
          preserveAspectRatio="xMidYMid slice"
          fill="none"
        >
          <g stroke="#FFFFFF" strokeOpacity="0.022" strokeWidth="1">
            <circle cx="720" cy="400" r="280" />
            <circle cx="720" cy="400" r="410" />
            <circle cx="720" cy="400" r="545" />
            <circle cx="720" cy="400" r="680" />
          </g>
        </svg>

        {/* Shared Ambient Background Watermark across ALL tabs */}
        <div
          aria-hidden="true"
          className="pointer-events-none fixed inset-0 left-0 lg:left-64 z-0 flex items-center justify-center overflow-hidden opacity-[0.065]"
        >
          <SeasonalBrandLockup variant="watermark" theme={monthlyTheme} />
        </div>

        {/* Top Utility Header */}
        <header className="sticky top-0 z-30 flex h-16 items-center justify-between gap-6 border-b border-white/[0.06] bg-[#070A0F]/85 px-6 backdrop-blur-md lg:static lg:z-10 lg:border-b-0 lg:bg-transparent lg:px-10 lg:backdrop-blur-none">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="rounded-lg border border-white/10 p-2 text-slate-300 hover:bg-white/10 lg:hidden"
              aria-label="Abrir menu"
            >
              <Menu className="h-4 w-4" />
            </button>

            <button
              type="button"
              onClick={() => {
                if (activeModuleTab === 'sorter') {
                  setActiveModuleTab('sorter');
                  setSorterExpanded(true);
                  setSorterSection('overview');
                } else if (activeModuleTab === 'inventario') {
                  setActiveModuleTab('inventario');
                  setInventoryExpanded(true);
                  setMainSection('overview');
                } else if (activeModuleTab === 'recebimento') {
                  setActiveModuleTab('recebimento');
                } else if (activeModuleTab === 'expedicao') {
                  setActiveModuleTab('expedicao');
                  setExpExpanded(true);
                  setExpSection('overview');
                } else {
                  setActiveModuleTab('estoque_geral');
                  setGeneralExpanded(true);
                  setGeneralSection('overview');
                }
              }}
              className="inline-flex items-center gap-2 font-mono text-[11px] font-medium tracking-wider text-slate-400 transition-colors hover:text-white whitespace-nowrap shrink-0"
            >
              <ArrowLeft className="h-3.5 w-3.5" />
              <span>
                {activeModuleTab === 'estoque_geral'
                  ? `ESTOQUE GERAL · ${
                      generalSection === 'overview'
                        ? 'VISÃO GERAL'
                        : 'HISTÓRICO E COMPARATIVO'
                    }`
                  : activeModuleTab === 'inventario'
                    ? `PICKING · ${
                        mainSection === 'overview' ? 'VISÃO GERAL' : 'RECUPERADOS E PENDENTES'
                      }`
                    : activeModuleTab === 'sorter'
                      ? `SORTER · ${
                          sorterSection === 'overview'
                            ? 'VISÃO GERAL'
                            : sorterSection === 'detailed'
                              ? 'VISÃO DETALHADA'
                              : 'HISTÓRICO E COMPARATIVO'
                        }`
                      : activeModuleTab === 'recebimento'
                        ? 'RECEBIMENTO · VISÃO GERAL'
                        : `EXPEDIÇÃO · ${
                            expSection === 'overview'
                              ? 'VISÃO GERAL'
                              : expSection === 'comparativo'
                                ? 'COMPARATIVO'
                                : expSection === 'destinos'
                                  ? 'DESTINOS'
                                  : 'HISTÓRICO'
                          }`}
              </span>
            </button>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            {canExportActiveTab && (
              <button
                type="button"
                onClick={handleExportActiveTabExcel}
                className="glow-card inline-flex items-center gap-2 rounded-full border border-emerald-400/25 bg-emerald-500/12 px-4 py-2 font-mono text-[11px] font-medium tracking-wider text-emerald-200 backdrop-blur-md transition-colors hover:border-emerald-300/45 hover:bg-emerald-500/20 hover:text-white whitespace-nowrap shrink-0"
                title="Exportar a aba atual em tabela Excel (.xlsx)"
              >
                <Download className="h-3.5 w-3.5 text-emerald-300" />
                <span>EXPORTAR EXCEL</span>
              </button>
            )}

            {(() => {
              const activeWb =
                activeModuleTab === 'estoque_geral'
                  ? generalStockWorkbook
                  : activeModuleTab === 'sorter'
                    ? sorterWorkbook
                    : activeModuleTab === 'recebimento'
                      ? recDerived.workbook
                      : activeModuleTab === 'expedicao'
                        ? expDerived.workbook
                        : workbook;
              const activeSheetIdx =
                activeModuleTab === 'estoque_geral'
                  ? generalStockSheetIndex
                  : activeModuleTab === 'sorter'
                    ? sorterSelectedSheetIndex
                    : activeModuleTab === 'recebimento'
                      ? recDerived.selectedSheetIndex
                      : activeModuleTab === 'expedicao'
                        ? expDerived.selectedSheetIndex
                        : selectedSheetIndex;
              if (!canManageFiles || !activeWb || activeWb.sheets.length <= 1) return null;
              return (
                <select
                  id="active-sheet-select"
                  name="activeSheetIndex"
                  value={activeSheetIdx}
                  onChange={(e) => handleSheetChange(Number(e.target.value))}
                  aria-label="Selecionar aba da planilha"
                  className="hidden h-9 rounded-full border border-white/15 bg-[#0D1118]/85 px-3.5 text-xs font-medium text-slate-200 backdrop-blur-md focus:border-[#DFC48F]/60 focus:outline-none sm:block"
                >
                  {activeWb.sheets.map((s, idx) => (
                    <option key={`${s.name}-${idx}`} value={idx}>
                      Aba: {s.name}
                    </option>
                  ))}
                </select>
              );
            })()}

            {canManageFiles && (
              <button
                type="button"
                onClick={() => {
                  generalUploadIntentRef.current = 'auto';
                  fileInputRef.current?.click();
                }}
                className="glow-card inline-flex items-center gap-2 rounded-full border border-white/15 bg-[#0D1118]/85 px-4 py-2 font-mono text-[11px] font-medium tracking-wider text-slate-100 backdrop-blur-md transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.07] whitespace-nowrap shrink-0"
              >
                <Paperclip className="h-3.5 w-3.5 text-[#DFC48F]" />
                <span>
                  ANEXAR NOVO ARQUIVO ·{' '}
                  {MODULE_TABS.find((t) => t.id === activeModuleTab)?.label}
                </span>
              </button>
            )}

            {canManageFiles &&
              ((activeModuleTab === 'estoque_geral' && generalStockFiles.length > 0) ||
                (activeModuleTab === 'inventario' && snapshots.length > 0) ||
                (activeModuleTab === 'sorter' && sorterSnapshots.length > 0) ||
                (activeModuleTab === 'recebimento' && recSnapshots.length > 0) ||
                (activeModuleTab === 'expedicao' && expSnapshots.length > 0)) && (
                <button
                  type="button"
                  onClick={() => setFilesModalOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0D1118]/85 px-3.5 py-2 font-mono text-[11px] font-medium tracking-wider text-slate-300 backdrop-blur-md transition-colors hover:border-[#DFC48F]/40 hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
                  title="Ver e gerenciar arquivos carregados"
                >
                  <FolderOpen className="h-3.5 w-3.5 text-[#DFC48F]/80" />
                  <span>
                    ARQUIVOS (
                    {activeModuleTab === 'estoque_geral'
                      ? generalStockFiles.length
                      : activeModuleTab === 'sorter'
                        ? sorterSnapshots.length
                        : activeModuleTab === 'recebimento'
                          ? recSnapshots.length
                          : activeModuleTab === 'expedicao'
                            ? expSnapshots.length
                            : snapshots.length}
                    )
                  </span>
                </button>
              )}

            {!isSharedLinkMode && (
              <button
                type="button"
                onClick={handleShare}
                disabled={
                  (generalStockFiles.length === 0 &&
                    !generalStockMapping &&
                    snapshots.length === 0 &&
                    sorterSnapshots.length === 0 &&
                    recSnapshots.length === 0 &&
                    expSnapshots.length === 0) ||
                  isSyncingCloud ||
                  isSyncingSorterCloud ||
                  isSyncingGeneralCloud ||
                  isSyncingRecCloud ||
                  isSyncingExpCloud
                }
                className="glow-card inline-flex items-center gap-2 rounded-full border border-white/15 bg-[#0D1118]/85 px-4 py-2 font-mono text-[11px] font-medium tracking-wider text-slate-100 backdrop-blur-md transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.07] disabled:opacity-40 whitespace-nowrap shrink-0"
              >
                {isSyncingCloud ||
                isSyncingSorterCloud ||
                isSyncingGeneralCloud ||
                isSyncingRecCloud ||
                isSyncingExpCloud ? (
                  <>
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#8BE2EE]" />
                    PUBLICANDO...
                  </>
                ) : shareCopied ? (
                  <>
                    <Check className="h-3.5 w-3.5 text-emerald-400" />
                    LINK COPIADO
                  </>
                ) : (
                  <>
                    <Link2 className="h-3.5 w-3.5 text-[#DFC48F]" />
                    COMPARTILHAR
                  </>
                )}
              </button>
            )}
            <button
              type="button"
              onClick={onLockSession}
              title="Bloquear acesso e retornar à tela de senha"
              className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0D1118]/85 px-3.5 py-2 font-mono text-[11px] font-medium tracking-wider text-slate-300 backdrop-blur-md transition-colors hover:border-[#DFC48F]/45 hover:bg-[#DFC48F]/10 hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
            >
              <Lock className="h-3.5 w-3.5 text-[#DFC48F]" />
              <span>Bloquear / Sair</span>
            </button>
          </div>
        </header>

        {/* Main Viewport */}
        <main className="relative z-10 flex-1 px-6 pb-10 pt-2 lg:px-10">
          {!storageReady ? (
            <div className="mx-auto max-w-4xl py-20 text-center font-mono text-xs text-slate-400">
              Carregando arquivos gravados...
            </div>
          ) : (() => {
            if (activeModuleTab === 'estoque_geral') {
              if (!activeGeneralStockFile && !generalStockMapping) {
                if (isSharedLinkMode || true) {
                  return (
                    <div className="mx-auto max-w-2xl py-16">
                      <div className="glow-card rounded-2xl border border-white/[0.08] bg-[#0B0E14]/80 p-8 text-center backdrop-blur-md">
                        <div className="mx-auto mb-4 flex justify-center">
                          <CeaSymbolBadge bgColor="#121620" sizeClass="h-12 w-12" />
                        </div>
                        <h2 className="text-lg font-bold text-white">
                          Estoque Geral aguardando arquivos
                        </h2>
                        <p className="mt-2 text-sm text-slate-300">
                          A aba principal ESTOQUE GERAL exibe a visão consolidada por FASE a partir do Relatório de Estoque CDA.
                        </p>
                        <div className="mt-6 flex flex-wrap justify-center gap-3">
                          <button
                            type="button"
                            onClick={() => {
                              generalUploadIntentRef.current = 'auto';
                              fileInputRef.current?.click();
                            }}
                            className="inline-flex items-center gap-2 rounded-full border border-white/35 bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] px-5 py-2.5 font-mono text-xs font-semibold text-[#11151C] shadow-[0_0_20px_rgba(227,184,104,0.22),0_0_24px_rgba(125,224,238,0.18)] transition hover:brightness-105"
                          >
                            <Paperclip className="h-4 w-4" />
                            ANEXAR PLANILHA CDA
                          </button>
                          <button
                            type="button"
                            onClick={() => void handleLoadGeneralStockDemo()}
                            className="inline-flex items-center gap-2 rounded-full border border-white/15 bg-[#0D1118] px-5 py-2 font-mono text-xs font-semibold text-slate-200 transition hover:border-[#DFC48F]/45 hover:bg-white/[0.07]"
                          >
                            <Sparkles className="h-3.5 w-3.5 text-[#8BE2EE]" />
                            CARREGAR DEMONSTRAÇÃO
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                }

                return (
                  <FileDropZone
                    mode="estoque_geral"
                    onFilesSelected={(files) => {
                      generalUploadIntentRef.current = 'auto';
                      handleFilesSelected(files);
                    }}
                    isLoading={isLoading}
                    error={parseError}
                  />
                );
              }

              return (
                <div className="mx-auto max-w-[1360px] space-y-6">
                  {/* Shared Executive Operation Header Banner */}
                  <div className="flex flex-wrap items-center justify-between gap-4">
                    <SeasonalBrandLockup variant="header" theme={monthlyTheme} />

                    <div className="flex items-center gap-2.5 shrink-0">
                      <span
                        className={`inline-flex items-center gap-1.5 rounded-full border px-4 py-1.5 font-mono text-[11px] font-semibold tracking-wider backdrop-blur-md ${monthlyTheme.pillBorderClass} ${monthlyTheme.pillBgClass} ${monthlyTheme.pillTextClass}`}
                      >
                        <Sparkles className="h-3 w-3 text-[#8BE2EE]" />
                        {monthlyTheme.monthLabel}
                      </span>
                      <span
                        className={`rounded-full px-4 py-1.5 font-mono text-[11px] font-bold tracking-wider ${monthlyTheme.campaignBadgeClass}`}
                      >
                        {monthlyTheme.campaignTag}
                      </span>
                    </div>
                  </div>

                  {isSyncingGeneralCloud && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-[#DFC48F]/25 bg-[#DFC48F]/[0.08] px-4 py-2 font-mono text-[11px] text-[#F3E1B9] backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-[#8BE2EE]" />
                      <span>Atualizando Estoque Geral automaticamente...</span>
                    </div>
                  )}

                  {cloudError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{cloudError}</span>
                      <button
                        type="button"
                        onClick={() => setCloudError(null)}
                        aria-label="Fechar erro"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {loadingStatus && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-[#56D0E8]/30 bg-[#56D0E8]/10 px-4 py-2.5 font-mono text-xs text-[#C7F2F9] backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-[#8BE2EE]" />
                      <span>{loadingStatus}</span>
                    </div>
                  )}

                  {parseError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{parseError}</span>
                      <button
                        type="button"
                        onClick={() => setParseError(null)}
                        aria-label="Fechar erro de leitura"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {uploadNotice && (
                    <div className="glow-card flex flex-wrap items-center justify-between gap-3 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-4 py-3 text-xs text-emerald-200 backdrop-blur-md">
                      <span>{uploadNotice}</span>
                      <button
                        type="button"
                        onClick={() => setUploadNotice(null)}
                        aria-label="Fechar aviso"
                        className="rounded p-0.5 text-emerald-300 hover:bg-emerald-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  <GeneralStockDashboard
                    reports={generalStockFiles}
                    activeReport={activeGeneralStockFile}
                    mapping={generalStockMapping}
                    activeSubTab={generalSection}
                    onSelectReport={setActiveGeneralStockId}
                    onRequestUploadReport={() => {
                      generalUploadIntentRef.current = 'report';
                      fileInputRef.current?.click();
                    }}
                    onRequestUploadMapping={() => {
                      generalUploadIntentRef.current = 'mapping';
                      fileInputRef.current?.click();
                    }}
                    onEnsureReportDetail={ensureGeneralReportDetail}
                    isLoadingReportDetail={Boolean(
                      activeGeneralStockFile &&
                        loadingGeneralDetailId === activeGeneralStockFile.id
                    )}
                    readOnly={!canManageFiles}
                    accentHex={monthlyTheme.accentHex}
                    accentSoftHex={monthlyTheme.accentSoftHex}
                  />
                </div>
              );
            }

            const isSorterView = activeModuleTab === 'sorter';

            if (isSorterView) {
              if (!activeSorterSnapshot) {
                if (isSharedLinkMode || true) {
                  return (
                    <div className="mx-auto max-w-2xl py-16">
                      <div className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/75 p-8 text-center backdrop-blur-md">
                        <div className="mx-auto mb-4 flex justify-center">
                          <CeaSymbolBadge bgColor={monthlyTheme.accentHex} sizeClass="h-12 w-12" />
                        </div>
                        <h2 className="text-lg font-bold text-white">
                          Painel Sorter aguardando arquivos
                        </h2>
                        <p className="mt-2 text-sm text-slate-300">
                          Anexe uma planilha Sorter para atualizar este painel automaticamente em tempo real.
                        </p>
                        <div className="mt-6 flex flex-wrap justify-center gap-3">
                          <button
                            type="button"
                            onClick={() => fileInputRef.current?.click()}
                            className="inline-flex items-center gap-2 rounded-xl px-5 py-2.5 font-mono text-xs font-semibold text-white transition hover:opacity-90 shadow-lg"
                            style={{ backgroundColor: monthlyTheme.accentHex }}
                          >
                            <Paperclip className="h-4 w-4" />
                            ANEXAR ARQUIVO SORTER
                          </button>
                          <button
                            type="button"
                            onClick={() => void handleLoadSorterDemo()}
                            className="inline-flex items-center gap-2 rounded-full border border-white/15 px-5 py-2 font-mono text-xs font-semibold text-slate-200 transition hover:bg-white/10"
                          >
                            <Sparkles className="h-3.5 w-3.5" />
                            Carregar demonstração
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                }

                return (
                  <FileDropZone
                    mode="sorter"
                    onFilesSelected={handleFilesSelected}
                    isLoading={isLoading}
                    error={parseError}
                  />
                );
              }

              return (
                <div className="mx-auto max-w-[1360px] space-y-6">
                  {/* Shared Seasonal Operation Header Banner */}
                  <div className="flex flex-wrap items-center justify-between gap-4">
                    <SeasonalBrandLockup variant="header" theme={monthlyTheme} />

                    <div className="flex items-center gap-2.5 shrink-0">
                      <span
                        className={`inline-flex items-center gap-1.5 rounded-full border px-4 py-1.5 font-mono text-[11px] font-semibold tracking-wider backdrop-blur-md ${monthlyTheme.pillBorderClass} ${monthlyTheme.pillBgClass} ${monthlyTheme.pillTextClass}`}
                      >
                        <Sparkles className="h-3 w-3 text-[#8BE2EE]" />
                        {monthlyTheme.monthLabel}
                      </span>
                      <span
                        className={`rounded-full px-4 py-1.5 font-mono text-[11px] font-bold tracking-wider ${monthlyTheme.campaignBadgeClass}`}
                      >
                        {monthlyTheme.campaignTag}
                      </span>
                    </div>
                  </div>

                  {/* Discreet Global Filter Strip: Floating Calendar + Sorter */}
                  <div className="relative z-30 flex flex-wrap items-center justify-between gap-2 px-1 py-0.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="inline-flex items-center gap-1 font-mono text-[10px] tracking-wider text-slate-500">
                        <Filter
                          className="h-3 w-3 opacity-80"
                          style={{ color: monthlyTheme.accentSoftHex }}
                        />
                        <span>FILTROS</span>
                      </span>

                      <DateMultiPicker
                        availableDays={sorterAvailableDays}
                        selectedDateKeys={sorterDateKeys}
                        onChange={setSorterDateKeys}
                        accentHex={monthlyTheme.accentHex}
                      />

                      <div className="inline-flex h-6 items-center gap-1.5 rounded-full border border-white/[0.08] bg-[#0B0D11]/75 px-2.5 font-mono text-[10px] text-slate-300 transition-colors hover:border-white/20">
                        <Workflow
                          className="h-2.5 w-2.5 shrink-0 opacity-80"
                          style={{ color: monthlyTheme.accentSoftHex }}
                        />
                        <select
                          id="sorter-filter-select"
                          name="sorterFilter"
                          aria-label="Filtrar por Sorter"
                          value={sorterFilter}
                          onChange={(e) => setSorterFilter(e.target.value)}
                          className="bg-transparent font-mono text-[10px] text-slate-200 focus:outline-none"
                        >
                          <option value="ALL" className="bg-[#0B0D11]">
                            Sorter: Todos
                          </option>
                          {sorterAvailableList.map((sName) => (
                            <option key={sName} value={sName} className="bg-[#0B0D11]">
                              {sName}
                            </option>
                          ))}
                        </select>
                      </div>

                      {(sorterDateKeys.length > 0 || sorterFilter !== 'ALL') && (
                        <button
                          type="button"
                          onClick={() => {
                            setSorterDateKeys([]);
                            setSorterFilter('ALL');
                          }}
                          className="inline-flex h-6 items-center gap-1 rounded-full px-2 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                        >
                          <X className="h-2.5 w-2.5" />
                          Limpar
                        </button>
                      )}
                    </div>
                  </div>

                  {isSyncingSorterCloud && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/25 bg-blue-500/10 px-4 py-2 font-mono text-[11px] text-blue-200 backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                      <span>Atualizando Sorter automaticamente...</span>
                    </div>
                  )}

                  {cloudError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{cloudError}</span>
                      <button
                        type="button"
                        onClick={() => setCloudError(null)}
                        aria-label="Fechar erro"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {loadingStatus && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/30 bg-blue-500/10 px-4 py-2.5 font-mono text-xs text-blue-200 backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                      <span>{loadingStatus}</span>
                    </div>
                  )}

                  {parseError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{parseError}</span>
                      <button
                        type="button"
                        onClick={() => setParseError(null)}
                        aria-label="Fechar erro de leitura"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {(uploadNotice || lastShareUrl) && (
                    <div className="glow-card space-y-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-4 py-3 text-xs text-emerald-200 backdrop-blur-md">
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <span>{uploadNotice || 'Link público direto para o dashboard:'}</span>
                        <button
                          type="button"
                          onClick={() => {
                            setUploadNotice(null);
                            setLastShareUrl(null);
                          }}
                          aria-label="Fechar aviso"
                          className="rounded p-0.5 text-emerald-300 hover:bg-emerald-500/20"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </div>
                      {lastShareUrl && !isSharedLinkMode && (
                        <div className="flex flex-wrap items-center gap-2 rounded-lg border border-emerald-500/25 bg-[#0B0D11]/80 px-3 py-2">
                          <input
                            id="sorter-share-url-input"
                            name="sorterShareUrl"
                            type="text"
                            readOnly
                            value={lastShareUrl}
                            onFocus={(e) => e.currentTarget.select()}
                            aria-label="Link público do dashboard"
                            className="min-w-0 flex-1 bg-transparent font-mono text-[11px] text-emerald-100 focus:outline-none"
                          />
                          <button
                            type="button"
                            onClick={async () => {
                              try {
                                await navigator.clipboard.writeText(lastShareUrl);
                                setShareCopied(true);
                                setTimeout(() => setShareCopied(false), 2600);
                              } catch {
                                setShareCopied(false);
                              }
                            }}
                            className="inline-flex items-center gap-1.5 rounded-full border border-emerald-400/35 bg-emerald-500/20 px-3 py-1 font-mono text-[10px] font-semibold text-emerald-100 hover:bg-emerald-500/30 whitespace-nowrap shrink-0"
                          >
                            {shareCopied ? (
                              <>
                                <Check className="h-3 w-3" />
                                COPIADO
                              </>
                            ) : (
                              <>
                                <Link2 className="h-3 w-3" />
                                COPIAR LINK DIRETO
                              </>
                            )}
                          </button>
                        </div>
                      )}
                    </div>
                  )}

                  <SorterDashboard
                    snapshots={sorterSnapshots}
                    activeSnapshot={activeSorterSnapshot}
                    columns={sorterColumns}
                    activeSubTab={sorterSection}
                    selectedDateKeys={sorterDateKeys}
                    selectedSorter={sorterFilter}
                    onSelectSorter={setSorterFilter}
                    onSwitchSubTab={setSorterSection}
                    onRequestUpload={() => fileInputRef.current?.click()}
                    readOnly={!canManageFiles}
                    onSelectSnapshot={(sid) => {
                      setActiveSorterId(sid);
                      setSorterDateKeys([]);
                      setSorterFilter('ALL');
                    }}
                    onUpdateCriteria={(nextCriteria) => {
                      const sh =
                        activeSorterSnapshot.workbook.sheets[
                          activeSorterSnapshot.selectedSheetIndex
                        ] || activeSorterSnapshot.workbook.sheets[0];
                      const ext = sh && !activeSorterSnapshot.isCloudCompact
                        ? extractSorterRawRows(sh, nextCriteria)
                        : null;
                      void updateActiveSorterSnapshot((s) => ({
                        ...s,
                        criteria: nextCriteria,
                        maxFileTimestampMs:
                          ext?.maxFileTimestampMs ?? s.maxFileTimestampMs,
                      }));
                    }}
                    accentHex={monthlyTheme.accentHex}
                    accentSoftHex={monthlyTheme.accentSoftHex}
                  />
                </div>
              );
            }

            if (activeModuleTab === 'recebimento' || activeModuleTab === 'expedicao') {
              const sector = activeModuleTab;
              const sectorLabel = sector === 'recebimento' ? 'RECEBIMENTO' : 'EXPEDIÇÃO';
              const sectorSnapshots = sector === 'recebimento' ? recSnapshots : expSnapshots;
              const sectorDerived = sector === 'recebimento' ? recDerived : expDerived;
              const sectorSection: InventorySubTab =
                sector === 'recebimento'
                  ? 'overview'
                  : expSection === 'recovered'
                    ? 'recovered'
                    : 'overview';
              const setSectorSection = setExpSection;
              const sectorFilter = sector === 'recebimento' ? recFilter : expFilter;
              const setSectorFilter = sector === 'recebimento' ? setRecFilter : setExpFilter;
              const isSyncingSector =
                sector === 'recebimento' ? isSyncingRecCloud : isSyncingExpCloud;
              const hasActiveSectorFilter =
                sectorFilter.selectedDateKeys.length > 0 || sectorFilter.position !== 'ALL';

              const hasSectorData =
                sector === 'expedicao'
                  ? Boolean(sectorDerived.activeSnapshot && sectorDerived.workbook)
                  : Boolean(
                      sectorDerived.activeSnapshot &&
                        sectorDerived.workbook &&
                        sectorDerived.activeSheet &&
                        sectorDerived.extraction &&
                        sectorDerived.filteredExtraction
                    );

              if (!hasSectorData) {
                return (
                  <FileDropZone
                    mode={sector}
                    onFilesSelected={handleFilesSelected}
                    isLoading={isLoading}
                    error={parseError}
                  />
                );
              }

              return (
                <div className="mx-auto max-w-[1360px] space-y-6">
                  {/* Shared Seasonal Operation Header Banner */}
                  <div className="flex flex-wrap items-center justify-between gap-4">
                    <SeasonalBrandLockup variant="header" theme={monthlyTheme} />

                    <div className="flex items-center gap-2.5 shrink-0">
                      <span
                        className={`inline-flex items-center gap-1.5 rounded-full border px-4 py-1.5 font-mono text-[11px] font-semibold tracking-wider backdrop-blur-md ${monthlyTheme.pillBorderClass} ${monthlyTheme.pillBgClass} ${monthlyTheme.pillTextClass}`}
                      >
                        <Sparkles className="h-3 w-3 text-[#8BE2EE]" />
                        {monthlyTheme.monthLabel}
                      </span>
                      <span
                        className={`rounded-full px-4 py-1.5 font-mono text-[11px] font-bold tracking-wider ${monthlyTheme.campaignBadgeClass}`}
                      >
                        {monthlyTheme.campaignTag}
                      </span>
                    </div>
                  </div>

                  {/* Global Filter Strip (Recebimento only; Expedição uses its dedicated PLT/OLPN/SKU filter) */}
                  {sector !== 'expedicao' && (
                  <div className="relative z-30 flex flex-wrap items-center justify-between gap-2 px-1 py-0.5">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="inline-flex items-center gap-1 font-mono text-[10px] tracking-wider text-slate-500">
                        <Filter
                          className="h-3 w-3 opacity-80"
                          style={{ color: monthlyTheme.accentSoftHex }}
                        />
                        <span>FILTROS</span>
                      </span>

                      <DateMultiPicker
                        availableDays={sectorDerived.availableDays}
                        selectedDateKeys={sectorFilter.selectedDateKeys}
                        onChange={(selectedDateKeys) =>
                          setSectorFilter((prev) => ({ ...prev, selectedDateKeys }))
                        }
                        accentHex={monthlyTheme.accentHex}
                      />

                      <div className="inline-flex h-6 items-center gap-1.5 rounded-full border border-white/[0.08] bg-[#0B0D11]/75 px-2.5 font-mono text-[10px] text-slate-300 transition-colors hover:border-white/20">
                        <MapPin
                          className="h-2.5 w-2.5 shrink-0 opacity-80"
                          style={{ color: monthlyTheme.accentSoftHex }}
                        />
                        <select
                          id={`${sector}-position-filter-select`}
                          name={`${sector}PositionFilter`}
                          aria-label="Filtrar por posição ou grupo"
                          value={sectorFilter.position}
                          onChange={(e) =>
                            setSectorFilter((prev) => ({ ...prev, position: e.target.value }))
                          }
                          className="bg-transparent font-mono text-[10px] text-slate-200 focus:outline-none"
                        >
                          <option value="ALL" className="bg-[#0B0D11]">
                            Posição / Grupo: Todos
                          </option>
                          {sectorDerived.availablePositions.map((code) => (
                            <option key={code} value={`CODE:${code}`} className="bg-[#0B0D11]">
                              {code}
                            </option>
                          ))}
                        </select>
                      </div>

                      {hasActiveSectorFilter && (
                        <button
                          type="button"
                          onClick={() => setSectorFilter(DEFAULT_GLOBAL_FILTER)}
                          className="inline-flex h-6 items-center gap-1 rounded-full px-2 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                        >
                          <X className="h-2.5 w-2.5" />
                          Limpar
                        </button>
                      )}
                    </div>
                  </div>
                  )}

                  {isSyncingSector && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/25 bg-blue-500/10 px-4 py-2 font-mono text-[11px] text-blue-200 backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                      <span>Atualizando {sectorLabel} automaticamente...</span>
                    </div>
                  )}

                  {cloudError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{cloudError}</span>
                      <button
                        type="button"
                        onClick={() => setCloudError(null)}
                        aria-label="Fechar erro"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {loadingStatus && (
                    <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/30 bg-blue-500/10 px-4 py-2.5 font-mono text-xs text-blue-200 backdrop-blur-md">
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                      <span>{loadingStatus}</span>
                    </div>
                  )}

                  {parseError && (
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                      <span>{parseError}</span>
                      <button
                        type="button"
                        onClick={() => setParseError(null)}
                        aria-label="Fechar erro de leitura"
                        className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  )}

                  {(uploadNotice || lastShareUrl) && (
                    <div className="glow-card space-y-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-4 py-3 text-xs text-emerald-200 backdrop-blur-md">
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <span>{uploadNotice || 'Link público direto para o dashboard:'}</span>
                        <div className="flex items-center gap-3 shrink-0">
                          {sector !== 'recebimento' &&
                            sectorSnapshots.length >= 2 &&
                            sectorSection !== 'recovered' && (
                              <button
                                type="button"
                                onClick={() => setSectorSection('recovered')}
                                className="font-semibold text-emerald-300 hover:underline whitespace-nowrap shrink-0"
                              >
                                Ver Histórico e Comparativo
                              </button>
                            )}
                          <button
                            type="button"
                            onClick={() => {
                              setUploadNotice(null);
                              setLastShareUrl(null);
                            }}
                            aria-label="Fechar aviso"
                            className="rounded p-0.5 text-emerald-300 hover:bg-emerald-500/20"
                          >
                            <X className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </div>
                      {lastShareUrl && !isSharedLinkMode && (
                        <div className="flex flex-wrap items-center gap-2 rounded-lg border border-emerald-500/25 bg-[#0B0D11]/80 px-3 py-2">
                          <input
                            id={`${sector}-share-url-input`}
                            name={`${sector}ShareUrl`}
                            type="text"
                            readOnly
                            value={lastShareUrl}
                            onFocus={(e) => e.currentTarget.select()}
                            aria-label="Link público do dashboard"
                            className="min-w-0 flex-1 bg-transparent font-mono text-[11px] text-emerald-100 focus:outline-none"
                          />
                          <button
                            type="button"
                            onClick={async () => {
                              try {
                                await navigator.clipboard.writeText(lastShareUrl);
                                setShareCopied(true);
                                setTimeout(() => setShareCopied(false), 2600);
                              } catch {
                                setShareCopied(false);
                              }
                            }}
                            className="inline-flex items-center gap-1.5 rounded-full border border-emerald-400/35 bg-emerald-500/20 px-3 py-1 font-mono text-[10px] font-semibold text-emerald-100 hover:bg-emerald-500/30 whitespace-nowrap shrink-0"
                          >
                            {shareCopied ? (
                              <>
                                <Check className="h-3 w-3" />
                                COPIADO
                              </>
                            ) : (
                              <>
                                <Link2 className="h-3 w-3" />
                                COPIAR LINK DIRETO
                              </>
                            )}
                          </button>
                        </div>
                      )}
                    </div>
                  )}

                  {sector === 'recebimento' ? (
                    <RecebimentoDashboard
                      key={`recebimento_${sectorDerived.activeSnapshot!.id}`}
                      extraction={sectorDerived.filteredExtraction!}
                      activeSnapshot={sectorDerived.activeSnapshot!}
                      readOnly={!canManageFiles}
                      onRequestUpload={() => fileInputRef.current?.click()}
                    />
                  ) : (
                    <ExpedicaoDashboard
                      key={`expedicao_${sectorDerived.activeSnapshot!.id}`}
                      activeSnapshot={sectorDerived.activeSnapshot}
                      snapshots={sectorDerived.orderedSnapshots}
                      section={expSection}
                      onChangeSection={setExpSection}
                      readOnly={!canManageFiles}
                      onRequestUpload={() => fileInputRef.current?.click()}
                      onSelectSnapshot={(id) => {
                        setExpActiveId(id);
                        setExpSection('overview');
                      }}
                      destinoMapping={expDestinoMapping}
                      onSaveDestinoMapping={handleSaveExpDestinoMapping}
                      onClearDestinoMapping={handleClearExpDestinoMapping}
                    />
                  )}
                </div>
              );
            }

            // PICKING view
            if (
              !activeSnapshot ||
              !workbook ||
              !activeSheet ||
              !extraction ||
              !filteredExtraction
            ) {
              return (
                <FileDropZone
                  mode="picking"
                  onFilesSelected={handleFilesSelected}
                  onLoadDemo={handleLoadDemo}
                  onDownloadTemplate={downloadTemplateXlsx}
                  isLoading={isLoading}
                  error={parseError}
                />
              );
            }

            return (
              <div className="mx-auto max-w-[1360px] space-y-6">
                {/* Shared Seasonal Operation Header Banner across ALL tabs */}
                <div className="flex flex-wrap items-center justify-between gap-4">
                  <SeasonalBrandLockup variant="header" theme={monthlyTheme} />

                  <div className="flex items-center gap-2.5 shrink-0">
                    <span
                      className={`inline-flex items-center gap-1.5 rounded-full border px-4 py-1.5 font-mono text-[11px] font-semibold tracking-wider backdrop-blur-md ${monthlyTheme.pillBorderClass} ${monthlyTheme.pillBgClass} ${monthlyTheme.pillTextClass}`}
                    >
                      <Sparkles className="h-3 w-3 text-[#8BE2EE]" />
                      {monthlyTheme.monthLabel}
                    </span>
                    <span
                      className={`rounded-full px-4 py-1.5 font-mono text-[11px] font-bold tracking-wider ${monthlyTheme.campaignBadgeClass}`}
                    >
                      {monthlyTheme.campaignTag}
                    </span>
                  </div>
                </div>

                {/* Discreet Global Filter Strip: Multi-Date Calendar + Posição */}
                <div className="relative z-30 flex flex-wrap items-center justify-between gap-2 px-1 py-0.5">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="inline-flex items-center gap-1 font-mono text-[10px] tracking-wider text-slate-500">
                      <Filter
                        className="h-3 w-3 opacity-80"
                        style={{ color: monthlyTheme.accentSoftHex }}
                      />
                      <span>FILTROS</span>
                    </span>

                    {/* Interactive Minimalist Multi-Date Calendar Picker */}
                    <DateMultiPicker
                      availableDays={availableDays}
                      selectedDateKeys={globalFilter.selectedDateKeys}
                      onChange={(selectedDateKeys) =>
                        setGlobalFilter((prev) => ({ ...prev, selectedDateKeys }))
                      }
                      accentHex={monthlyTheme.accentHex}
                    />

                    {/* Discreet Posição Filter */}
                    <div className="inline-flex h-6 items-center gap-1.5 rounded-full border border-white/[0.08] bg-[#0B0D11]/75 px-2.5 font-mono text-[10px] text-slate-300 transition-colors hover:border-white/20">
                      <MapPin
                        className="h-2.5 w-2.5 shrink-0 opacity-80"
                        style={{ color: monthlyTheme.accentSoftHex }}
                      />
                      <select
                        id="picking-position-filter-select"
                        name="pickingPositionFilter"
                        aria-label="Filtrar por posição"
                        value={globalFilter.position}
                        onChange={(e) =>
                          setGlobalFilter((prev) => ({ ...prev, position: e.target.value }))
                        }
                        className="bg-transparent font-mono text-[10px] text-slate-200 focus:outline-none"
                      >
                        <option value="ALL" className="bg-[#0B0D11]">
                          Posição: Todas
                        </option>
                        <optgroup label="Grupos Padrão" className="bg-[#0B0D11]">
                          <option value="FAMILY:PICSHORT">PICSHORT</option>
                          <option value="FAMILY:SUBIDA">SUBIDA</option>
                          <option value="FAMILY:RUA">RUA</option>
                        </optgroup>
                        {availablePositions.some(
                          (code) => code !== 'PICSHORT' && code !== 'SUBIDA' && code !== 'RUA'
                        ) && (
                          <optgroup label="Posições / Variações" className="bg-[#0B0D11]">
                            {availablePositions
                              .filter(
                                (code) =>
                                  code !== 'PICSHORT' && code !== 'SUBIDA' && code !== 'RUA'
                              )
                              .map((code) => (
                                <option key={code} value={`CODE:${code}`}>
                                  {code}
                                </option>
                              ))}
                          </optgroup>
                        )}
                      </select>
                    </div>

                    {hasActiveFilter && (
                      <button
                        type="button"
                        onClick={() => setGlobalFilter(DEFAULT_GLOBAL_FILTER)}
                        className="inline-flex h-6 items-center gap-1 rounded-full px-2 font-mono text-[10px] text-slate-400 transition-colors hover:bg-white/[0.06] hover:text-white whitespace-nowrap shrink-0"
                      >
                        <X className="h-2.5 w-2.5" />
                        Limpar
                      </button>
                    )}
                  </div>
                </div>

                {isSyncingCloud && (
                  <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/25 bg-blue-500/10 px-4 py-2 font-mono text-[11px] text-blue-200 backdrop-blur-md">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                    <span>Atualizando automaticamente...</span>
                  </div>
                )}

                {cloudError && (
                  <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                    <span>{cloudError}</span>
                    <button
                      type="button"
                      onClick={() => setCloudError(null)}
                      aria-label="Fechar erro"
                      className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                )}

                {loadingStatus && (
                  <div className="flex items-center gap-2.5 rounded-xl border border-blue-500/30 bg-blue-500/10 px-4 py-2.5 font-mono text-xs text-blue-200 backdrop-blur-md">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-blue-400" />
                    <span>{loadingStatus}</span>
                  </div>
                )}

                {parseError && (
                  <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-red-500/35 bg-red-500/10 px-4 py-2.5 text-xs text-red-200 backdrop-blur-md">
                    <span>{parseError}</span>
                    <button
                      type="button"
                      onClick={() => setParseError(null)}
                      aria-label="Fechar erro de leitura"
                      className="rounded p-0.5 text-red-300 hover:bg-red-500/20"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                )}

                {(uploadNotice || lastShareUrl) && (
                  <div className="glow-card space-y-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-4 py-3 text-xs text-emerald-200 backdrop-blur-md">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <span>{uploadNotice || 'Link público direto para o dashboard:'}</span>
                      <div className="flex items-center gap-3 shrink-0">
                        {snapshots.length >= 2 && mainSection !== 'recovered' && (
                          <button
                            type="button"
                            onClick={() => setMainSection('recovered')}
                            className="font-semibold text-emerald-300 hover:underline whitespace-nowrap shrink-0"
                          >
                            Ver Recuperados e Pendentes
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => {
                            setUploadNotice(null);
                            setLastShareUrl(null);
                          }}
                          aria-label="Fechar aviso"
                          className="rounded p-0.5 text-emerald-300 hover:bg-emerald-500/20"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    </div>
                    {lastShareUrl && !isSharedLinkMode && (
                      <div className="flex flex-wrap items-center gap-2 rounded-lg border border-emerald-500/25 bg-[#0B0D11]/80 px-3 py-2">
                        <input
                          id="picking-share-url-input"
                          name="pickingShareUrl"
                          type="text"
                          readOnly
                          value={lastShareUrl}
                          onFocus={(e) => e.currentTarget.select()}
                          aria-label="Link público do dashboard"
                          className="min-w-0 flex-1 bg-transparent font-mono text-[11px] text-emerald-100 focus:outline-none"
                        />
                        <button
                          type="button"
                          onClick={async () => {
                            try {
                              await navigator.clipboard.writeText(lastShareUrl);
                              setShareCopied(true);
                              setTimeout(() => setShareCopied(false), 2600);
                            } catch {
                              setShareCopied(false);
                            }
                          }}
                          className="inline-flex items-center gap-1.5 rounded-full border border-emerald-400/35 bg-emerald-500/20 px-3 py-1 font-mono text-[10px] font-semibold text-emerald-100 hover:bg-emerald-500/30 whitespace-nowrap shrink-0"
                        >
                          {shareCopied ? (
                            <>
                              <Check className="h-3 w-3" />
                              COPIADO
                            </>
                          ) : (
                            <>
                              <Link2 className="h-3 w-3" />
                              COPIAR LINK DIRETO
                            </>
                          )}
                        </button>
                      </div>
                    )}
                  </div>
                )}

                {mainSection === 'overview' && (
                  <OverviewDashboard
                    key={`picking_${baselineSnapshot?.id || 'none'}_${latestPickingSnapshot?.id || activeSnapshot.id}`}
                    extraction={filteredExtraction}
                    criteria={criteria}
                    columns={columns}
                    snapshots={orderedPickingSnapshots}
                    baselineSnapshotId={baselineSnapshot?.id || ''}
                    afterSnapshotId={latestPickingSnapshot?.id || afterSnap?.id || ''}
                    globalFilter={globalFilter}
                    readOnly={!canManageFiles}
                    onRequestUpload={() => fileInputRef.current?.click()}
                    onOpenDetailedHistory={() => setMainSection('recovered')}
                    accentHex={monthlyTheme.accentHex}
                    accentSoftHex={monthlyTheme.accentSoftHex}
                    generalStockFiles={generalStockFiles}
                    c1KardexFiles={c1KardexFiles}
                    onEnsureGeneralDetail={ensureGeneralReportDetail}
                  />
                )}

                {mainSection === 'recovered' && (
                  <SnapshotCompareView
                    key={`picking_${baselineSnapshot?.id || 'none'}_${afterSnap?.id || ''}`}
                    snapshots={snapshots}
                    baselineSnapshotId={baselineSnapshot?.id || ''}
                    beforeSnapshotId={beforeSnap?.id || ''}
                    afterSnapshotId={afterSnap?.id || ''}
                    globalFilter={globalFilter}
                    accentHex={monthlyTheme.accentHex}
                    accentSoftHex={monthlyTheme.accentSoftHex}
                    readOnly={!canManageFiles}
                    onRequestUpload={() => fileInputRef.current?.click()}
                  />
                )}
              </div>
            );
          })()}
        </main>
      </div>

      {/* Trava / Confirmação de Destino dos Arquivos Anexados */}
      {pendingUploadFiles.length > 0 && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm"
          onClick={() => setPendingUploadFiles([])}
        >
          <div
            className="glow-card w-full max-w-lg rounded-2xl border border-white/15 bg-[#101217] p-6 text-slate-100 shadow-2xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-4">
              <div className="flex items-center gap-3">
                <div
                  className="flex h-10 w-10 items-center justify-center rounded-xl text-white shrink-0"
                  style={{ backgroundColor: monthlyTheme.accentHex }}
                >
                  <ShieldAlert className="h-5 w-5" />
                </div>
                <div>
                  <h2 className="text-base font-bold text-white">
                    {pendingUploadFiles.length === 1
                      ? 'Confirmar Aba para Leitura do Arquivo'
                      : `Confirmar Aba para Leitura (${pendingUploadFiles.length} Arquivos)`}
                  </h2>
                  <p className="mt-0.5 text-xs text-slate-400">
                    Trava de segurança para evitar mistura de planilhas entre setores.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setPendingUploadFiles([])}
                aria-label="Cancelar anexo"
                className="rounded-lg p-1.5 text-slate-400 hover:bg-white/10 hover:text-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4 max-h-40 space-y-2 overflow-y-auto pr-1">
              {pendingUploadFiles.map((file, idx) => (
                <div
                  key={`${file.name}-${file.size}-${idx}`}
                  className="flex items-center gap-3 rounded-xl border border-white/10 bg-[#0B0D11]/90 px-3.5 py-2.5"
                >
                  <FileSpreadsheet
                    className="h-4 w-4 shrink-0"
                    style={{ color: monthlyTheme.accentSoftHex }}
                  />
                  <div className="min-w-0 flex-1">
                    <div className="truncate font-mono text-xs font-semibold text-white">
                      {file.name}
                    </div>
                    <div className="mt-0.5 font-mono text-[10px] text-slate-400">
                      {(file.size / 1024).toFixed(1)} KB
                      {idx === 0 && (
                        <>
                          {' '}
                          · Aba ativa:{' '}
                          <strong className="text-slate-200">
                            {MODULE_TABS.find((t) => t.id === activeModuleTab)?.label}
                          </strong>
                        </>
                      )}
                    </div>
                  </div>
                  {pendingUploadFiles.length > 1 && (
                    <button
                      type="button"
                      onClick={() =>
                        setPendingUploadFiles((prev) => prev.filter((_, i) => i !== idx))
                      }
                      aria-label={`Remover ${file.name}`}
                      className="rounded-md p-1 text-slate-500 hover:bg-white/10 hover:text-white"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-5">
              <div className="mb-2 font-mono text-[11px] font-semibold tracking-wider text-slate-400">
                SELECIONE PARA QUAL ABA{' '}
                {pendingUploadFiles.length === 1 ? 'O ARQUIVO DEVE SER LIDO:' : 'OS ARQUIVOS DEVEM SER LIDOS:'}
              </div>
              <div className="grid grid-cols-2 gap-2.5">
                {MODULE_TABS.map((tab) => {
                  const selected = pendingTargetTab === tab.id;
                  return (
                    <button
                      key={tab.id}
                      type="button"
                      onClick={() => setPendingTargetTab(tab.id)}
                      className={`flex flex-col items-start rounded-xl border px-3.5 py-2.5 text-left transition-all ${
                        selected
                          ? 'border-white/40 bg-white/[0.09] text-white'
                          : 'border-white/10 bg-[#0B0D11]/70 text-slate-400 hover:border-white/25 hover:text-slate-200'
                      }`}
                    >
                      <div className="flex w-full items-center justify-between gap-2">
                        <span className="font-mono text-xs font-bold tracking-wider">
                          {tab.label}
                        </span>
                        {tab.configured ? (
                          <span className="rounded-full bg-emerald-500/20 px-2 py-0.5 font-mono text-[9px] font-semibold text-emerald-300">
                            ATIVA
                          </span>
                        ) : (
                          <span className="rounded-full bg-amber-500/15 px-2 py-0.5 font-mono text-[9px] font-semibold text-amber-300">
                            TRAVADA
                          </span>
                        )}
                      </div>
                      <span className="mt-1 line-clamp-2 text-[11px] leading-snug text-slate-400">
                        {tab.id === 'estoque_geral'
                          ? 'Visão Consolidada e Histórico CDA'
                          : tab.id === 'inventario'
                            ? 'Colunas C, L e S · Base 13/11'
                            : tab.id === 'sorter'
                              ? 'Colunas F, G e H · Histórico e Alertas'
                              : tab.id === 'recebimento'
                                ? 'Posições e Histórico de Recebimento'
                                : 'Posições e Histórico de Expedição'}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            {pendingTargetTab === 'estoque_geral' ? (
              <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-3.5 py-3 text-xs text-emerald-200">
                <Check className="mt-0.5 h-4 w-4 shrink-0 text-emerald-400" />
                <span>
                  {pendingUploadFiles.length === 1
                    ? 'O arquivo será processado'
                    : `Os ${pendingUploadFiles.length} arquivos serão processados`}{' '}
                  na aba principal <strong className="text-white">ESTOQUE GERAL</strong> para consolidar o{' '}
                  <strong className="text-white">Relatório de Estoque CDA</strong> por FASE e histórico diário.
                </span>
              </div>
            ) : pendingTargetTab === 'inventario' ? (
              <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-3.5 py-3 text-xs text-emerald-200">
                <Check className="mt-0.5 h-4 w-4 shrink-0 text-emerald-400" />
                <span>
                  {pendingUploadFiles.length === 1
                    ? 'O arquivo será processado'
                    : `Os ${pendingUploadFiles.length} arquivos serão processados`}{' '}
                  na aba <strong className="text-white">PICKING</strong>, mantendo a Base 13/11 congelada na Visão Geral e ordenando cada data final no Histórico Diário.
                </span>
              </div>
            ) : pendingTargetTab === 'sorter' ? (
              <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-3.5 py-3 text-xs text-emerald-200">
                <Check className="mt-0.5 h-4 w-4 shrink-0 text-emerald-400" />
                <span>
                  {pendingUploadFiles.length === 1
                    ? 'O arquivo será processado'
                    : `Os ${pendingUploadFiles.length} arquivos serão processados`}{' '}
                  na aba <strong className="text-white">SORTER</strong> lendo os totais das{' '}
                  <strong className="text-white">Colunas F e G</strong>, a{' '}
                  <strong className="text-white">Diferença</strong> por Sorter na{' '}
                  <strong className="text-white">Coluna H (SORTER01, SORTER02, SORTER03)</strong> e alimentando o Histórico e Comparativo entre datas.
                </span>
              </div>
            ) : (
              <div className="mt-4 flex items-start gap-2.5 rounded-xl border border-emerald-500/30 bg-emerald-500/10 px-3.5 py-3 text-xs text-emerald-200">
                <Check className="mt-0.5 h-4 w-4 shrink-0 text-emerald-400" />
                <span>
                  {pendingUploadFiles.length === 1
                    ? 'O arquivo será processado'
                    : `Os ${pendingUploadFiles.length} arquivos serão processados`}{' '}
                  na aba{' '}
                  <strong className="text-white">
                    {MODULE_TABS.find((t) => t.id === pendingTargetTab)?.label}
                  </strong>{' '}
                  detectando automaticamente posição/grupo, quantidade e data para montar a Visão Geral e o Histórico Comparativo entre datas.
                </span>
              </div>
            )}

            <div className="mt-5 flex items-center justify-end gap-2.5">
              <button
                type="button"
                onClick={() => setPendingUploadFiles([])}
                className="rounded-full border border-white/15 px-4 py-2 text-xs font-medium text-slate-300 hover:bg-white/10"
              >
                Cancelar
              </button>
              {(() => {
                const pendingMeta = MODULE_TABS.find((t) => t.id === pendingTargetTab);
                const isTargetConfigured = Boolean(pendingMeta?.configured);
                return (
                  <button
                    type="button"
                    disabled={!isTargetConfigured || isLoading}
                    onClick={handleConfirmPendingUpload}
                    className="inline-flex items-center gap-2 rounded-full px-5 py-2 text-xs font-semibold text-white transition-opacity hover:opacity-90 disabled:cursor-not-allowed disabled:opacity-40"
                    style={{ backgroundColor: monthlyTheme.accentHex }}
                  >
                    {isTargetConfigured ? (
                      <>
                        <Check className="h-3.5 w-3.5" />
                        {pendingUploadFiles.length === 1
                          ? `Confirmar e Ler em ${pendingMeta?.label}`
                          : `Confirmar e Ler ${pendingUploadFiles.length} Arquivos`}
                      </>
                    ) : (
                      <>
                        <Lock className="h-3.5 w-3.5" />
                        Leitura travada em {pendingMeta?.label}
                      </>
                    )}
                  </button>
                );
              })()}
            </div>
          </div>
        </div>
      )}

      {/* Modal de Arquivos Carregados */}
      {filesModalOpen && canManageFiles && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-4 backdrop-blur-sm"
          onClick={() => setFilesModalOpen(false)}
        >
          <div
            className="glow-card flex max-h-[85vh] w-full max-w-2xl flex-col rounded-2xl border border-white/15 bg-[#101217] p-6 text-slate-100 shadow-2xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-4 border-b border-white/[0.08] pb-4">
              <div>
                <h2 className="text-base font-bold text-white">
                  {activeModuleTab === 'estoque_geral'
                    ? 'Relatórios Carregados · ESTOQUE GERAL'
                    : activeModuleTab === 'sorter'
                      ? 'Arquivos Carregados · SORTER'
                      : activeModuleTab === 'recebimento'
                        ? 'Arquivos Carregados · RECEBIMENTO'
                        : activeModuleTab === 'expedicao'
                          ? 'Arquivos Carregados · EXPEDIÇÃO'
                          : 'Arquivos Carregados · PICKING'}
                </h2>
                <p className="mt-1 text-xs text-slate-400">
                  Planilhas indexadas por data do relatório para histórico e comparativo diário.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setFilesModalOpen(false)}
                aria-label="Fechar lista de arquivos"
                className="rounded-lg p-1.5 text-slate-400 hover:bg-white/10 hover:text-white"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4 flex-1 space-y-2 overflow-y-auto pr-1">
              {activeModuleTab === 'estoque_geral'
                ? generalStockFiles.map((rec) => {
                    const sh =
                      rec.workbook.sheets[rec.selectedSheetIndex] || rec.workbook.sheets[0];
                    const reportDate = getGeneralStockReportDateKey(rec);
                    const cutoffDate = subtractDaysIso(reportDate, 1);
                    const analytics = extractGeneralStockReportAnalytics(
                      rec,
                      generalStockMapping
                    );
                    const totalAccumulated = analytics.totals.totalL;
                    return (
                      <div
                        key={rec.id}
                        className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-4 py-3"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="rounded-md bg-white/[0.08] px-2 py-0.5 font-mono text-[11px] font-bold text-white">
                              {formatIsoDatePtBr(reportDate)}
                            </span>
                            <span className="rounded-md bg-cyan-500/15 px-2 py-0.5 font-mono text-[10px] font-semibold text-cyan-300">
                              Corte D-1: até {formatIsoDatePtBr(cutoffDate)}
                            </span>
                            <span className="font-mono text-[11px] font-semibold text-emerald-300 tabular-nums">
                              {formatPtBrNumber(totalAccumulated)} peças acumuladas
                            </span>
                            <span className="rounded-md bg-white/[0.05] px-2 py-0.5 font-mono text-[10px] text-slate-400">
                              {sh?.name || 'Planilha'}
                            </span>
                            <span className="font-mono text-[10px] text-slate-500 tabular-nums">
                              {(rec.workbook.fileSize / 1024).toFixed(1)} KB
                            </span>
                          </div>
                          <div
                            className="mt-1 truncate font-mono text-xs text-slate-300"
                            title={rec.workbook.fileName}
                          >
                            {rec.workbook.fileName}
                          </div>
                        </div>

                        <div className="flex items-center gap-2 shrink-0">
                          {rec.id !== activeGeneralStockFile?.id && (
                            <button
                              type="button"
                              onClick={() => {
                                setActiveGeneralStockId(rec.id);
                                setFilesModalOpen(false);
                              }}
                              className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-white/[0.06] px-3 py-1.5 font-mono text-[10px] font-medium text-slate-200 transition-colors hover:bg-white/[0.12] whitespace-nowrap shrink-0"
                            >
                              Selecionar
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => void handleDeleteGeneralStockFile(rec.id)}
                            className="inline-flex items-center gap-1.5 rounded-full border border-red-500/25 bg-red-500/10 px-3 py-1.5 font-mono text-[10px] font-medium text-red-300 transition-colors hover:bg-red-500/20 whitespace-nowrap shrink-0"
                            title="Remover este arquivo"
                          >
                            <Trash2 className="h-3 w-3" />
                            Remover
                          </button>
                        </div>
                      </div>
                    );
                  })
                : activeModuleTab === 'sorter'
                  ? sorterSnapshots.map((snap) => {
                    const analytics = extractSorterAnalytics(snap);
                    const reportDate = getSorterReportDateKey(snap);
                    const cutoffDate = subtractDaysIso(reportDate, 1);
                    return (
                      <div
                        key={snap.id}
                        className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-4 py-3"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="rounded-md bg-white/[0.08] px-2 py-0.5 font-mono text-[11px] font-bold text-white">
                              {formatIsoDatePtBr(reportDate)}
                            </span>
                            <span className="rounded-md bg-cyan-500/15 px-2 py-0.5 font-mono text-[10px] font-semibold text-cyan-300">
                              Corte D-1: até {formatIsoDatePtBr(cutoffDate)}
                            </span>
                            <span className="font-mono text-[11px] text-cyan-300 tabular-nums">
                              Col. {snap.criteria.colFLetter}:{' '}
                              {formatPtBrNumber(analytics.geral.totalF)}
                            </span>
                            <span className="font-mono text-[11px] text-violet-300 tabular-nums">
                              Col. {snap.criteria.colGLetter}:{' '}
                              {formatPtBrNumber(analytics.geral.totalG)}
                            </span>
                            <span className="font-mono text-[11px] font-semibold text-emerald-300 tabular-nums">
                              Saldo dif.: {formatPtBrNumber(analytics.geral.diff)}
                            </span>
                          </div>
                          <div
                            className="mt-1 truncate font-mono text-xs text-slate-300"
                            title={snap.workbook.fileName}
                          >
                            {snap.workbook.fileName}
                          </div>
                        </div>

                        <button
                          type="button"
                          onClick={() => void handleDeleteSorterSnapshot(snap.id)}
                          className="inline-flex items-center gap-1.5 rounded-full border border-red-500/25 bg-red-500/10 px-3 py-1.5 font-mono text-[10px] font-medium text-red-300 transition-colors hover:bg-red-500/20 whitespace-nowrap shrink-0"
                          title="Remover este arquivo"
                        >
                          <Trash2 className="h-3 w-3" />
                          Remover
                        </button>
                      </div>
                    );
                  })
                : (activeModuleTab === 'recebimento'
                    ? recSnapshots
                    : activeModuleTab === 'expedicao'
                      ? expSnapshots
                      : snapshots
                  ).map((snap) => {
                    const reportKey = getSnapshotReportDateKey(snap);
                    const reportLabel = formatIsoDatePtBr(reportKey);
                    const cutoffKey = getSnapshotCutoffDateKey(snap);
                    const cutoffLabel = formatIsoDatePtBr(cutoffKey);
                    const ext = extractTransientDataForSnapshot(snap);
                    const recs = ext?.records || [];
                    const isBase = isBaseline1311Snapshot(snap);
                    const isPickingBase = isPicking1311Baseline(snap);
                    const isSector =
                      activeModuleTab === 'recebimento' || activeModuleTab === 'expedicao';
                    const accumulatedTotal = recs.reduce(
                      (acc, r) => acc + (Number.isFinite(r.quantity) ? r.quantity : 0),
                      0
                    );

                    return (
                      <div
                        key={snap.id}
                        className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-4 py-3"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="rounded-md bg-white/[0.08] px-2 py-0.5 font-mono text-[11px] font-bold text-white">
                              {reportLabel}
                            </span>
                            {isBase && (
                              <span className="rounded-md bg-blue-500/20 px-2 py-0.5 font-mono text-[10px] font-semibold text-blue-300">
                                {isSector ? 'BASE INICIAL' : 'BASE 13/11'}
                              </span>
                            )}
                            <span className="rounded-md bg-cyan-500/15 px-2 py-0.5 font-mono text-[10px] font-semibold text-cyan-300">
                              {isPickingBase
                                ? `Corte Base: até ${cutoffLabel}`
                                : `Corte D-1: até ${cutoffLabel}`}
                            </span>
                            {recs.length === 0 ? (
                              <span className="rounded-md bg-amber-500/20 px-2 py-0.5 font-mono text-[10px] font-semibold text-amber-300">
                                0 registros lidos · reanexar arquivo
                              </span>
                            ) : (
                              <span className="font-mono text-[11px] font-semibold text-emerald-300 tabular-nums">
                                {formatPtBrNumber(accumulatedTotal)} peças acumuladas
                              </span>
                            )}
                          </div>
                          <div
                            className="mt-1 truncate font-mono text-xs text-slate-300"
                            title={snap.workbook.fileName}
                          >
                            {snap.workbook.fileName}
                          </div>
                        </div>

                        <button
                          type="button"
                          onClick={() => {
                            if (activeModuleTab === 'recebimento' || activeModuleTab === 'expedicao') {
                              void handleDeleteSectorSnapshot(activeModuleTab, snap.id);
                            } else {
                              void handleDeleteSnapshot(snap.id);
                            }
                          }}
                          className="inline-flex items-center gap-1.5 rounded-full border border-red-500/25 bg-red-500/10 px-3 py-1.5 font-mono text-[10px] font-medium text-red-300 transition-colors hover:bg-red-500/20 whitespace-nowrap shrink-0"
                          title="Remover este arquivo"
                        >
                          <Trash2 className="h-3 w-3" />
                          Remover
                        </button>
                      </div>
                    );
                  })}
            </div>

            <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border-t border-white/[0.08] pt-4">
              <button
                type="button"
                onClick={() => {
                  setFilesModalOpen(false);
                  fileInputRef.current?.click();
                }}
                className="inline-flex items-center gap-2 rounded-full px-4 py-2 font-mono text-xs font-semibold text-white transition-opacity hover:opacity-90"
                style={{ backgroundColor: monthlyTheme.accentHex }}
              >
                <Paperclip className="h-3.5 w-3.5" />
                Anexar / Substituir Arquivos
              </button>
              <button
                type="button"
                onClick={() => setFilesModalOpen(false)}
                className="rounded-full border border-white/15 px-4 py-2 text-xs font-medium text-slate-300 hover:bg-white/10"
              >
                Fechar
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export type PickingFamily = 'PICSHORT' | 'SUBIDA' | 'RUA';
export type TransientFamily = PickingFamily | 'SORTER';

export interface ParsedCell {
  raw: string | number | boolean | Date | null;
  formatted: string;
  type: 's' | 'n' | 'b' | 'd' | 'e' | 'z';
  numFmt?: string;
}

export interface SheetColumnInfo {
  index: number;
  letter: string;
  header: string;
  sampleValues: string[];
}

export interface SheetC1IlpnEntry {
  p: string;
  plt?: string;
}

export interface SheetC1HistoryIndex {
  byPlt: Record<string, string>;
  byIlpn: Record<string, SheetC1IlpnEntry>;
}

export interface C1KardexFileRecord {
  id: string;
  source: 'picking' | 'estoque_geral';
  reportDateIso: string;
  reportDateLabel: string;
  fileName: string;
  uploadedAtIso: string;
  byPlt: Record<string, string>;
  byIlpn: Record<string, SheetC1IlpnEntry>;
}

export interface ParsedSheetData {
  name: string;
  rowCount: number;
  colCount: number;
  rows: ParsedCell[][];
  hasDetectedHeader: boolean;
  isCloudCompact?: boolean;
  isInventoryCompact?: boolean;
  detectedMaxCalendarDate?: string | null;
  c1HistoryIndex?: SheetC1HistoryIndex;
}

export interface ParsedWorkbookData {
  fileName: string;
  fileSize: number;
  extension: string;
  loadedAt: string;
  sheets: ParsedSheetData[];
}

export interface TransientRecord {
  rowNumber: number; // 1-based Excel row number
  rawPosition: string;
  normalizedCode: string;
  family: TransientFamily;
  variation: string;
  quantity: number;
  allocatedQty?: number;
  allocatableQty?: number;
  dateKey: string; // YYYY-MM-DD for calendar dates, or normalized label
  dateLabel: string; // DD/MM/YYYY or raw label
  dateSortValue: number;
  isCalendarDate: boolean;
  ilpn?: string;
  plt?: string;
  plts?: Record<string, number>;
  commodity?: string;
  department?: string;
  user?: string;
  rawRow: ParsedCell[];
}

export interface IgnoredPositionSummary {
  value: string;
  count: number;
  totalQty: number;
}

export interface TransientExtractionResult {
  records: TransientRecord[];
  days: { key: string; label: string; sortValue: number; isCalendarDate: boolean }[];
  totalRowsEvaluated: number;
  ignoredPositions: IgnoredPositionSummary[];
  ignoredRowCount: number;
  emptyPositionRowCount: number;
}

export interface CriteriaConfig {
  positionColLetter: string;
  quantityColLetter: string;
  dateColLetter: string;
  hasHeaderRow: boolean;
  positionMatchMode?: 'transient' | 'recebimento' | 'empty_col_c' | 'all_positions' | 'expedicao';
  enabledFamilies: Record<PickingFamily, boolean>;
  excludeZeroQty: boolean;
  minQty: string;
  maxQty: string;
  textFilter: string;
  alerts: Record<PickingFamily, number | null>;
}

export type FilterOperator = 'contains' | 'equals' | 'not_equals' | 'gt' | 'gte' | 'lt' | 'lte';

export interface CustomFilterRule {
  id: string;
  colLetter: string;
  operator: FilterOperator;
  value: string;
}

export type AggregationType = 'sum' | 'count' | 'avg' | 'min' | 'max';

export interface CustomExplorerConfig {
  groupByCol: string;
  valueCol: string;
  compareCol: string;
  aggregation: AggregationType;
  filters: CustomFilterRule[];
}

export interface ExpedicaoCompactRow {
  /** PLT (Coluna D) — '' when blank */
  plt: string;
  /** OLPN (Coluna B) — '' when blank */
  olpn: string;
  /** SKU (Coluna C) — '' when blank */
  sku: string;
  /** Soma da Coluna J (Peças / Quantidade) */
  qty: number;
  /** Quantidade de linhas originais agregadas */
  rowCount: number;
  /** Grupo da ordem (Coluna K): Cabide vs B2B Transferência vs Outros */
  orderGroup?: 'cabide' | 'b2b_transferencia' | 'outros';
  /** Código de Destino (Coluna I) — '' when blank */
  destino?: string;
}

export interface ExpedicaoDestinoMappingRule {
  code: string;
  label: string;
  extra?: string;
}

export interface ExpedicaoDestinoMappingConfig {
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  rules: ExpedicaoDestinoMappingRule[];
}

export interface ExpedicaoGroupTotals {
  totalPecas: number;
  uniqueOlpns: number;
  uniqueSkus: number;
  uniquePlts: number;
  totalRows: number;
}

export interface ExpedicaoCloudSummary {
  totalPecas: number;
  uniqueOlpns: number;
  uniqueSkus: number;
  uniquePlts: number;
  totalRows: number;
  /** 'v2_grouped' splits by (group, PLT); 'v3_destinos' also preserves Coluna I (destino) */
  rowFormat?: 'v2_grouped' | 'v3_destinos';
  /** Compact TSV with prefix-omission ('=' repeats previous group/destino/PLT/OLPN) */
  packedRows: string;
  /** Compact TSV per (group, PLT): GROUP\tPLT\tONDAS\tTIPOS[\tDATES_ISO] */
  pltMetaPacked?: string;
  /** Latest calendar date (YYYY-MM-DD) detected inside the sheet */
  maxDateIso?: string;
  /** Detected date column letter (e.g. 'L', 'S') */
  dateColLetter?: string;
  /** Exact full-file totals separated by Cabide vs B2B Transferência (Col. K) */
  byOrderGroup?: {
    cabide: ExpedicaoGroupTotals;
    b2bTransferencia: ExpedicaoGroupTotals;
    outros?: ExpedicaoGroupTotals;
  };
  headers?: {
    olpn: string;
    sku: string;
    plt: string;
    qty: string;
    onda?: string;
    tipoOrdem?: string;
    destino?: string;
    date?: string;
  };
  /** Metadata pointer to gzip-compressed detail chunks in panels/expedicao/expedicao_details */
  detailMeta?: GeneralStockCloudDetailMeta;
}

export interface SavedSnapshot {
  id: string;
  label: string;
  extractedDate: string; // YYYY-MM-DD
  extractedAtIso: string;
  workbook: ParsedWorkbookData;
  selectedSheetIndex: number;
  criteria: CriteriaConfig;
  isBaseline?: boolean;
  c1HistoryIndex?: SheetC1HistoryIndex;
  expedicaoData?: ExpedicaoCloudSummary;
}

export interface GlobalFilterState {
  selectedDateKeys: string[]; // [] = ALL dates; otherwise list of YYYY-MM-DD / dateKey
  position: string;           // 'ALL' | 'FAMILY:PICSHORT' | 'FAMILY:SUBIDA' | 'FAMILY:RUA' | 'CODE:...'
}

export type SorterAlertTier =
  | 'decision_48h'
  | 'critical_7d'
  | 'adjustable_over_7d'
  | 'undated';

export type SorterReferenceMode = 'now' | 'file_max';

export interface SorterCriteriaConfig {
  colFLetter: string;
  colGLetter: string;
  colHLetter: string;
  dateColLetter: string;
  hasHeaderRow: boolean;
  referenceMode: SorterReferenceMode;
  manualDateCol?: boolean;
}

export interface SorterRowRecord {
  rowNumber: number;
  setor: string;
  estilo: string;
  unitPrice: number;
  sorter: string;
  rawSorter: string;
  colF: number;
  colG: number;
  diff: number;
  totalValue: number;
  dateKey: string;
  dateLabel: string;
  timestampMs: number | null;
  durationHours?: number | null;
  hasTime: boolean;
  isCalendarDate: boolean;
}

export interface SorterCloudBucket {
  s: string; // normalized sorter name (e.g. SORTER01)
  d: string; // dateKey
  l: string; // dateLabel
  t: number; // timestampMs (0 if undated, <0 if elapsed duration)
  h: boolean; // hasTime
  c: boolean; // isCalendarDate
  f: number; // sum Coluna F
  g: number; // sum Coluna G
  n: number; // rowCount
  st?: string; // Setor (Coluna C)
  es?: string; // Estilo (Coluna D)
  u?: number; // Preço Unitário (Coluna E)
  v?: number; // Valor Total da Diferença ((F - G) * E)
}

export interface SorterCloudSampleRow {
  r: number; // rowNumber
  s: string; // sorter
  d: string; // dateLabel
  t: number; // timestampMs
  f: number; // Coluna F
  g: number; // Coluna G
  diff: number; // F - G
  st?: string; // Setor (Coluna C)
  es?: string; // Estilo (Coluna D)
  u?: number; // Preço Unitário (Coluna E)
  v?: number; // Valor Total ((F - G) * E)
}

export interface SorterSavedSnapshot {
  id: string;
  label: string;
  extractedDate: string;
  extractedAtIso: string;
  workbook: ParsedWorkbookData;
  selectedSheetIndex: number;
  criteria: SorterCriteriaConfig;
  maxFileTimestampMs?: number | null;
  cloudBuckets?: SorterCloudBucket[];
  cloudSampleRows?: SorterCloudSampleRow[];
  cloudHeaders?: {
    f: string;
    g: string;
    h: string;
    d: string;
  };
  isCloudCompact?: boolean;
}

export const GENERAL_STOCK_CATEGORIES = [
  'Avaria',
  'CQ',
  'Devolução',
  'Expedição',
  'Importado',
  'Pendencias Importado',
  'Picking',
  'Posição de estoque',
  'Pré Sorter',
  'Recebimento',
  'Reintegração',
  'Sem endereço',
  'Sem utilização',
  'Sorter',
  'Subida',
] as const;

export type GeneralStockCategory = (typeof GENERAL_STOCK_CATEGORIES)[number];

export interface GeneralStockMappingRule {
  variation: string;
  normalizedKey: string;
  compactKey: string;
  category: GeneralStockCategory;
  rawCategory: string;
}

export interface GeneralStockMappingConfig {
  id: string;
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  rules: GeneralStockMappingRule[];
  ignoredRowsCount: number;
}

export interface GeneralStockCloudBucket {
  d: string; // dateKey
  l: string; // dateLabel
  s: number; // sortValue
  cd: boolean; // isCalendarDate
  p: string; // rawPosition
  c: string; // canonical FASE (or '' if unmapped)
  ql: number; // totalL
  qm: number; // totalM
  n: number; // rowCount
}

export interface GeneralStockCloudSampleRow {
  r: number; // rowNumber
  p: string; // rawPosition
  c: string; // canonical FASE (or '')
  ql: number; // qtyL
  qm: number; // qtyM
  d: string; // dateKey
  dl: string; // dateLabel
}

export interface GeneralStockCloudDetailMeta {
  docPrefix: string;
  chunkCount: number;
  compressed: boolean;
  sig: string;
}

export interface GeneralStockFileRecord {
  id: string;
  label: string;
  uploadedAtIso: string;
  detectedDate?: string; // YYYY-MM-DD
  workbook: ParsedWorkbookData;
  selectedSheetIndex: number;
  cloudBuckets?: GeneralStockCloudBucket[];
  cloudSampleRows?: GeneralStockCloudSampleRow[];
  cloudHeaders?: {
    pos: string;
    colL: string;
    colM: string;
    colN: string;
  };
  isCloudCompact?: boolean;
  c1HistoryIndex?: SheetC1HistoryIndex;
  /** Compact TSV index preserving Posição (Col C), Data, PLT (Col P), ILPN (Col E) and quantities after compaction */
  pltIlpnPacked?: string;
  /** Metadata pointer to compressed detail chunks stored in Firestore subcollection */
  cloudDetailMeta?: GeneralStockCloudDetailMeta;
}

export interface GeneralStockRowRecord {
  rowNumber: number;
  rawPosition: string;
  category: GeneralStockCategory | null;
  matchedRuleVariation: string | null;
  qtyL: number;
  qtyM: number;
  diff: number;
  dateKey: string;
  dateLabel: string;
  monthKey: string;
  monthLabel: string;
  isCalendarDate: boolean;
  ilpn?: string;
  plt?: string;
  commodity?: string;
  department?: string;
}

export interface GeneralStockVariationSummary {
  rawPosition: string;
  rowCount: number;
  totalL: number;
  totalM: number;
  diff: number;
}

export interface GeneralStockCategorySummary {
  category: GeneralStockCategory;
  color: string;
  rowCount: number;
  totalL: number;
  totalM: number;
  diff: number;
  shareL: number;
  hasDivergence: boolean;
  isCriticalCategory: boolean;
  alertLevel: 'divergence' | 'attention' | 'ok';
  variations: GeneralStockVariationSummary[];
  rows: GeneralStockRowRecord[];
}

export interface GeneralStockUnmappedSummary {
  rawPosition: string;
  rowCount: number;
  totalL: number;
  totalM: number;
  diff: number;
}

export interface GeneralStockMonthOption {
  key: string; // YYYY-MM
  label: string; // Nov/2026
  sortValue: number;
}

export interface GeneralStockDeadlineTierCategoryItem {
  category: GeneralStockCategory;
  color: string;
  totalL: number;
  totalM: number;
  diff: number;
  rowCount: number;
  shareL: number;
}

export interface GeneralStockDeadlineTierPositionItem {
  rawPosition: string;
  category: GeneralStockCategory;
  color: string;
  totalL: number;
  totalM: number;
  diff: number;
  rowCount: number;
  shareL: number;
}

export interface GeneralStockDeadlineTierStats {
  totalL: number;
  totalM: number;
  diff: number;
  rowCount: number;
  shareL: number;
  categories?: GeneralStockDeadlineTierCategoryItem[];
  positions?: GeneralStockDeadlineTierPositionItem[];
}

export interface GeneralStockDeadlineTiers {
  decision48h: GeneralStockDeadlineTierStats;
  critical7d: GeneralStockDeadlineTierStats;
  adjustableOver7d: GeneralStockDeadlineTierStats;
}

export interface GeneralStockReportAnalytics {
  headers: {
    pos: string;
    colL: string;
    colM: string;
    colN: string;
  };
  totals: {
    totalL: number;
    totalM: number;
    diff: number;
    mappedRows: number;
    unmappedRows: number;
    unmappedTotalL: number;
    unmappedTotalM: number;
    unmappedDiff: number;
    divergenceCategoriesCount: number;
    criticalCategoriesCount: number;
  };
  categories: GeneralStockCategorySummary[];
  unmapped: GeneralStockUnmappedSummary[];
  availableMonths: GeneralStockMonthOption[];
  availableDays: { key: string; label: string; sortValue: number; isCalendarDate: boolean }[];
  hasInSheetDates: boolean;
  deadlineTiers?: GeneralStockDeadlineTiers;
}
export interface HistoricoTotaisPrazo {
  ate48h: number;
  ate1semana: number;
  acima1semana: number;
  semData?: number;
}

export interface HistoricoTotaisFaseSetorItem {
  nome: string;
  onHand: number;
  allocated: number;
  qtyAlocavel: number;
  total: number;
  ate48h?: number;
  ate1semana?: number;
  acima1semana?: number;
}

export interface HistoricoTotaisDoc {
  id: string;
  data: string; // YYYY-MM-DD
  nomeAba: string; // 'ESTOQUE GERAL' | 'PICKING' | 'SORTER' | 'RECEBIMENTO' | 'EXPEDIÇÃO'
  abaId: 'estoque_geral' | 'inventario' | 'sorter' | 'recebimento' | 'expedicao';
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  uploadedAtIso: string;
  fileName: string;
  fileSize?: number;
  onHand: number;
  allocated: number;
  qtyAlocavel: number;
  totaisPorPrazo: HistoricoTotaisPrazo;
  porFaseSetor: Record<string, HistoricoTotaisFaseSetorItem>;
  createdAt?: unknown;
  updatedAt?: unknown;
}

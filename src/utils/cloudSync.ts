import {
  collection,
  doc,
  getDoc,
  getDocFromCache,
  getDocFromServer,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  writeBatch,
  type DocumentReference,
  type DocumentSnapshot,
} from 'firebase/firestore';
import {
  db,
  isFirestoreQuotaExceeded,
  isQuotaExceededError,
  markFirestoreQuotaExceeded,
} from '../firebase';
import type {
  C1KardexFileRecord,
  CriteriaConfig,
  ExpedicaoCloudSummary,
  ExpedicaoDestinoMappingConfig,
  ExpedicaoDestinoMappingRule,
  GeneralStockCloudBucket,
  GeneralStockCloudDetailMeta,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
  GeneralStockMappingRule,
  ParsedCell,
  ParsedSheetData,
  SavedSnapshot,
  SheetC1IlpnEntry,
  SorterCloudBucket,
  SorterCriteriaConfig,
  SorterSavedSnapshot,
  TransientFamily,
} from '../types/warehouse';
import {
  colLetterToIndex,
  extractC1HistoryIndexFromSheet,
  extractTransientData,
} from './excelParser';
import {
  getExpedicaoSummaryFromSnapshot,
  normalizeDestinoCodeKey,
  trimExpedicaoSummaryToCharLimit,
} from './expedicaoEngine';
import {
  buildGeneralStockCloudPayloadData,
  getReportDefaultIsoDate,
  normalizeCategoryName,
  normalizeCompactKey,
  normalizePlainText,
} from './generalStockEngine';
import { buildSorterCloudPayloadData } from './sorterEngine';
import {
  deduplicateGeneralStockFilesByReportDate,
  deduplicateSnapshotsByReportDate,
  deduplicateSorterSnapshotsByReportDate,
  detectIsoDateFromFilename,
  formatIsoDatePtBr,
  getGeneralStockReportDateKey,
  getSnapshotCutoffDateKey,
  getSnapshotReportDateKey,
  getSorterReportDateKey,
  getTodayIsoDate,
  isBaseline1311Snapshot,
  sortGeneralStockFilesChronologically,
  sortSnapshotsChronologically,
} from './snapshotStorage';

export const DEFAULT_PANEL_ID = 'principal';
export const DEPARA_DOC_ID = 'depara_mapa';
export const EXP_DESTINOS_DEPARA_DOC_ID = 'expedicao_destinos_depara';
export const C1_KARDEX_DOC_ID = 'c1_kardex';
export const SYNC_METADATA_DOC_ID = 'sync_metadata';

export const LOCAL_SYNC_CLIENT_ID = `cli_${Date.now().toString(36)}_${Math.random()
  .toString(36)
  .slice(2, 8)}`;

export type SyncTabKey =
  | 'picking'
  | 'c1_kardex'
  | 'sorter'
  | 'estoque_geral'
  | 'depara_mapa'
  | 'recebimento'
  | 'expedicao'
  | 'expedicao_destinos_depara';

export interface SyncTabMetaEntry {
  rev: string;
  updatedAtMs: number;
  clientId: string;
}

export interface CloudSyncMetadataDoc {
  id: string;
  updatedAtMs: number;
  lastTab: SyncTabKey;
  lastClientId: string;
  tabs?: Partial<Record<SyncTabKey, SyncTabMetaEntry>>;
}

const MAX_DOC_BYTES = 700_000;
const FALLBACK_MAX_DOC_BYTES = 520_000;
const MAX_ITEMS_PER_CHUNK_DOC = 500;
const WRITE_BATCH_MAX_OPS = 20;
const WRITE_BATCH_MAX_BYTES = 3_500_000;
const LOCAL_CACHE_PREFIX = 'transitolog_tab_cache_v3_';
const DEPARA_LOCAL_CACHE_KEY = 'transitolog_depara_cloud_cache_v3';
const EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY = 'transitolog_exp_destinos_depara_cloud_cache_v1';
const C1_KARDEX_LOCAL_CACHE_KEY = 'transitolog_c1_kardex_cloud_cache_v1';
const OVERFLOW_SIG_MANIFEST_KEY = 'transitolog_overflow_sig_manifest_v1';

// Guarantees at most 1 Firestore network read per document per session unless forceServer=true
const sessionReadCache = new Map<string, unknown>();
const lastWrittenOverflowSigCache = new Map<string, string>();
const lastPublishedTabPayloadSig = new Map<string, string>();

export function clearSessionReadCache(): void {
  sessionReadCache.clear();
}

export function cacheCloudBundleRaw(docId: string, raw: unknown): void {
  if (!docId || !raw) return;
  const key =
    docId === DEPARA_DOC_ID
      ? DEPARA_LOCAL_CACHE_KEY
      : docId === EXP_DESTINOS_DEPARA_DOC_ID
        ? EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY
        : docId === C1_KARDEX_DOC_ID
          ? C1_KARDEX_LOCAL_CACHE_KEY
          : `${LOCAL_CACHE_PREFIX}${docId}`;
  writeLocalJson(key, raw);
}

function getUtf8ByteLength(text: string): number {
  try {
    if (typeof TextEncoder !== 'undefined') {
      return new TextEncoder().encode(text).length;
    }
  } catch {
    // fallback below
  }
  return text.length * 2;
}

function fitsWithinByteLimit(payload: unknown, limitBytes: number = MAX_DOC_BYTES): boolean {
  try {
    const serialized = JSON.stringify(payload);
    return getUtf8ByteLength(serialized) <= limitBytes;
  } catch {
    return false;
  }
}

export interface CloudCompactRecord {
  d: string; // dateKey (Coluna S)
  l: string; // dateLabel
  s: number; // dateSortValue
  c: boolean; // isCalendarDate
  p: string; // normalizedCode (Local, Coluna C)
  f: TransientFamily;
  q: number; // total quantity (On Hand - Coluna L)
  a?: number; // total allocated quantity (Allocated - Coluna M)
  av?: number; // total allocatable quantity (QTY Alocavel - Coluna N)
  n: number; // rowCount
  r?: number; // first 1-based Excel row number
  il?: string; // legacy ILPN
  pl?: string; // legacy single PLT
  plts?: Record<string, number>; // legacy map: ALL distinct PLTs -> summed quantity
  ilpns?: Record<string, number>; // legacy map: ALL distinct ILPNs without PLT -> summed quantity
  pltIlpns?: Record<string, Record<string, number>>; // legacy nested map: PLT -> { ILPN -> qty }
  pltsP?: string; // packed "PLT\tQTY\n..." (zero dynamic Firestore map keys / index entries)
  ilpnsP?: string; // packed "ILPN\tQTY\n..."
  pltIlpnsP?: string; // packed "PLT\tILPN\tQTY\n..."
  metaP?: string; // packed "G|P|I\t[CODE\t]COMMODITIES\tDEPARTMENTS\n..."
}

export interface CloudSnapshotDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  hasDetectedHeader: boolean;
  extractedDate: string;
  extractedAtIso: string;
  isBaseline: boolean;
  positionColLetter: string;
  quantityColLetter: string;
  dateColLetter: string;
  records: CloudCompactRecord[];
  /** Compact TSV string for consolidated KPI records (zero nested map index entries) */
  recordsP?: string;
  /** Compact JSON string for latest detailed records (zero nested map index entries) */
  recordsJ?: string;
  /** Metadata pointer to chunked (<=500 records/chunk) gzip detail docs in snapshot_chunks */
  recordsChunkMeta?: GeneralStockCloudDetailMeta;
  expedicaoData?: ExpedicaoCloudSummary;
}

export const SNAPSHOT_BUNDLE_FORMAT_VERSION = 'packed_v9_batch_kpi';

export interface CloudTabSnapshotsBundleDoc {
  id: string;
  panelId: string;
  tab: 'picking' | 'recebimento' | 'expedicao';
  ownerUid: string;
  isPublished: boolean;
  formatVersion?: string;
  baselineSnapshotId: string;
  latestSnapshotId: string;
  snapshots: CloudSnapshotDoc[];
  overflowChunkCount?: number;
  overflowSig?: string;
  deletedIds?: string[];
  clearedAtIso?: string;
}

export interface CloudPanelLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  formatVersion?: string;
  baselineSnapshotId: string;
  latestSnapshotId: string;
  snapshots: SavedSnapshot[];
  deletedIds?: string[];
  clearedAtIso?: string;
  recoveredFromLegacy?: boolean;
}

export const SORTER_BUNDLE_FORMAT_VERSION = 'sorter_v3_packed_batch';

export interface CloudSorterSnapshotDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  hasDetectedHeader: boolean;
  extractedDate: string;
  extractedAtIso: string;
  colFLetter: string;
  colGLetter: string;
  colHLetter: string;
  dateColLetter: string;
  colFHeader: string;
  colGHeader: string;
  colHHeader: string;
  dateHeader: string;
  referenceMode: string;
  maxFileDateIso: string;
  buckets?: SorterCloudBucket[];
  /** Packed TSV string of SorterCloudBucket rows (zero nested map index entries) */
  bucketsP?: string;
  /** Optional pointer to chunked (<=500 buckets/chunk) gzip docs in sorter_chunks */
  bucketsChunkMeta?: GeneralStockCloudDetailMeta;
}

export interface CloudTabSorterBundleDoc {
  id: string;
  panelId: string;
  tab: 'sorter';
  ownerUid: string;
  isPublished: boolean;
  formatVersion?: string;
  snapshots: CloudSorterSnapshotDoc[];
  overflowChunkCount?: number;
  overflowSig?: string;
  deletedIds?: string[];
  clearedAtIso?: string;
}

export interface CloudSorterLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  formatVersion?: string;
  snapshots: SorterSavedSnapshot[];
  deletedIds?: string[];
  clearedAtIso?: string;
}

export interface CloudGeneralStockReportDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  label: string;
  fileName: string;
  fileSize: number;
  extension: string;
  sheetName: string;
  selectedSheetIndex: number;
  detectedDate: string;
  uploadedAtIso: string;
  colPosHeader: string;
  colLHeader: string;
  colMHeader: string;
  colNHeader: string;
  buckets?: GeneralStockCloudBucket[];
  cats?: string[];
  packedBuckets?: string;
  detailMeta?: GeneralStockCloudDetailMeta;
}

export const GENERAL_STOCK_BUNDLE_FORMAT_VERSION = 'general_v5_packed_all_reports';

export interface CloudTabGeneralStockBundleDoc {
  id: string;
  panelId: string;
  tab: 'estoque_geral';
  ownerUid: string;
  isPublished: boolean;
  formatVersion?: string;
  reports: CloudGeneralStockReportDoc[];
  overflowChunkCount?: number;
  overflowSig?: string;
  deletedIds?: string[];
  clearedAtIso?: string;
}

export interface CloudDeParaDoc {
  id: string;
  isPublished: boolean;
  ownerUid: string;
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  ignoredRowsCount: number;
  /** Packed newline-delimited variations per category (zero array index write amplification) */
  byCategoryP?: Record<string, string>;
  byCategory?: Record<string, string[]>;
  packedRules?: string[];
  rules?: { v: string; k?: string; ck?: string; c: string; rc?: string }[];
}

export interface CloudGeneralStockLoadResult {
  exists: boolean;
  isPublished: boolean;
  ownerUid: string | null;
  formatVersion?: string;
  reports: GeneralStockFileRecord[];
  mapping: GeneralStockMappingConfig | null;
  deletedIds?: string[];
  clearedAtIso?: string;
}

export interface PublishSnapshotsResult {
  publishedDatesMap: Map<string, string>;
  publishedHashesMap: Map<string, string>;
  orderedDateLabels: string[];
}

export function sanitizeFirestoreId(id: string): string {
  const cleaned = id.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 128);
  return cleaned || `id_${Date.now()}`;
}

export const ESTOQUE_GERAL_DOC_ID = 'estoque_geral';
export const PICKING_DOC_ID = 'picking';
export const SORTER_DOC_ID = 'sorter';
export const RECEBIMENTO_DOC_ID = 'recebimento';
export const EXPEDICAO_DOC_ID = 'expedicao';

export function getSorterCloudPanelId(_panelId: string = DEFAULT_PANEL_ID): string {
  return SORTER_DOC_ID;
}

export function getSectorCloudPanelId(
  _panelId: string = DEFAULT_PANEL_ID,
  sector: 'recebimento' | 'expedicao' = 'recebimento'
): string {
  return sector === 'recebimento' ? RECEBIMENTO_DOC_ID : EXPEDICAO_DOC_ID;
}

export function getTabDocIdForSnapshots(panelIdOrTab: string = DEFAULT_PANEL_ID): {
  docId: string;
  tab: 'picking' | 'recebimento' | 'expedicao';
} {
  const clean = sanitizeFirestoreId(panelIdOrTab).toLowerCase();
  if (
    clean === 'recebimento' ||
    clean.includes('recebimento') ||
    clean.endsWith('_recebimento') ||
    clean.endsWith('_tab_recebimento')
  ) {
    return { docId: RECEBIMENTO_DOC_ID, tab: 'recebimento' };
  }
  if (
    clean === 'expedicao' ||
    clean.includes('expedicao') ||
    clean.endsWith('_expedicao') ||
    clean.endsWith('_tab_expedicao')
  ) {
    return { docId: EXPEDICAO_DOC_ID, tab: 'expedicao' };
  }
  return { docId: PICKING_DOC_ID, tab: 'picking' };
}

export function getTabDocIdForSorter(_panelId?: string): string {
  return SORTER_DOC_ID;
}

export function getTabDocIdForGeneralStock(_panelId?: string): string {
  return ESTOQUE_GERAL_DOC_ID;
}

export function getPanelIdFromUrl(): string {
  if (typeof window === 'undefined') return DEFAULT_PANEL_ID;
  const params = new URLSearchParams(window.location.search);
  const raw = params.get('painel')?.trim();
  if (raw && /^[a-zA-Z0-9_-]{1,64}$/.test(raw)) {
    return raw;
  }
  return DEFAULT_PANEL_ID;
}

export function isReadOnlyQueryParam(): boolean {
  if (typeof window === 'undefined') return false;
  const params = new URLSearchParams(window.location.search);
  const modo = params.get('modo')?.trim().toLowerCase();
  const view = params.get('view')?.trim().toLowerCase();
  const isSharedHost = window.location.hostname.startsWith('ais-pre-');
  return isSharedHost || modo === 'leitura' || view === '1' || view === 'true';
}

export function buildShareUrl(
  panelId: string = DEFAULT_PANEL_ID,
  readOnly = true
): string {
  if (readOnly && panelId === DEFAULT_PANEL_ID) {
    return 'https://ais-pre-e6nhj4kxdsxxndfus2nwm4-232220072253.us-west2.run.app/?modo=leitura';
  }
  if (typeof window === 'undefined') return 'https://ais-pre-e6nhj4kxdsxxndfus2nwm4-232220072253.us-west2.run.app/?modo=leitura';
  let origin = window.location.origin;
  if (origin.includes('ais-dev-')) {
    origin = origin.replace('ais-dev-', 'ais-pre-');
  }
  const url = new URL(origin);
  url.pathname = '/';
  url.search = '';
  if (panelId && panelId !== DEFAULT_PANEL_ID) {
    url.searchParams.set('painel', panelId);
  }
  if (readOnly) {
    url.searchParams.set('modo', 'leitura');
  }
  url.hash = '';
  return url.toString();
}

export async function saveHistoricoTotaisDoc(
  panelId: string,
  tabId: string,
  nomeAba: string,
  reportDate: string,
  fileName: string,
  fileSize: number,
  onHand: number,
  allocated: number,
  qtyAlocavel: number,
  totaisPorPrazo: { ate48h: number; ate1semana: number; acima1semana: number; semData?: number },
  porFaseSetor: Record<string, { nome: string; onHand: number; allocated: number; qtyAlocavel: number; total: number }>,
  ownerUid: string
): Promise<void> {
  if (isFirestoreQuotaExceeded()) return;
  try {
    const docId = sanitizeFirestoreId(`${panelId}_${tabId}_${reportDate}`);
    const ref = doc(db, 'historico_totais', docId);
    const payload = sanitizeFirestorePayload({
      id: docId,
      data: reportDate,
      nomeAba,
      abaId: tabId,
      panelId: sanitizeFirestoreId(panelId),
      ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
      isPublished: true,
      uploadedAtIso: new Date().toISOString(),
      fileName: nonEmptyTrimmed(fileName, 'planilha.xlsx', 200),
      fileSize: Number.isFinite(fileSize) ? fileSize : 0,
      onHand: Number.isFinite(onHand) ? onHand : 0,
      allocated: Number.isFinite(allocated) ? allocated : 0,
      qtyAlocavel: Number.isFinite(qtyAlocavel) ? qtyAlocavel : 0,
      totaisPorPrazo,
      porFaseSetor,
      updatedAt: serverTimestamp(),
      createdAt: serverTimestamp(),
    });
    await setDoc(ref, payload);
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
    }
  }
}

function nonEmptyTrimmed(value: string | undefined | null, fallback: string, maxLen: number): string {
  const cleaned = String(value ?? '').trim();
  return (cleaned || fallback).slice(0, maxLen);
}

function readLocalJson<T>(key: string): T | null {
  if (typeof window === 'undefined' || !window.localStorage) return null;
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return null;
    return JSON.parse(raw) as T;
  } catch {
    return null;
  }
}

function writeLocalJson(key: string, value: unknown): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // localStorage quota exceeded — ignore safely
  }
}

function removeLocalJson(key: string): void {
  if (typeof window === 'undefined' || !window.localStorage) return;
  try {
    window.localStorage.removeItem(key);
  } catch {
    // ignore
  }
}

/**
 * Single-document read helper:
 * - Never throws on quota limit (silently marks quota exceeded and returns null so localStorage cache serves UI).
 * - Makes at most 1 single-document getDoc call.
 */
async function readSingleDocQuietly(
  ref: DocumentReference,
  forceServer = false
): Promise<DocumentSnapshot | null> {
  if (isFirestoreQuotaExceeded()) {
    try {
      return await getDocFromCache(ref);
    } catch {
      return null;
    }
  }
  try {
    return forceServer ? await getDocFromServer(ref) : await getDoc(ref);
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
    }
    try {
      return await getDocFromCache(ref);
    } catch {
      return null;
    }
  }
}

function sanitizeFirestorePayload<T>(obj: T): T {
  if (obj === null || typeof obj === 'boolean' || typeof obj === 'string') {
    return obj;
  }
  if (typeof obj === 'number') {
    return (Number.isFinite(obj) ? obj : 0) as unknown as T;
  }
  if (obj === undefined) {
    return null as unknown as T;
  }
  if (Array.isArray(obj)) {
    const out: unknown[] = [];
    for (const item of obj) {
      if (item === undefined) continue;
      out.push(sanitizeFirestorePayload(item));
    }
    return out as unknown as T;
  }
  if (typeof obj === 'object') {
    const proto = Object.getPrototypeOf(obj);
    if (proto !== Object.prototype && proto !== null) {
      // Preserve Firestore sentinels (e.g. serverTimestamp()) and special objects untouched
      return obj;
    }
    const cleaned: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
      if (v === undefined) continue;
      cleaned[k] = sanitizeFirestorePayload(v);
    }
    return cleaned as unknown as T;
  }
  return obj;
}

interface WriteDocResult {
  ok: boolean;
  quotaExceeded?: boolean;
  isSizeOrInvalidArg?: boolean;
  error?: unknown;
}

function isFirestoreSizeOrInvalidArgError(error: unknown): boolean {
  const msg = error instanceof Error ? error.message : String(error ?? '');
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code ?? '')
      : '';
  return (
    code === 'invalid-argument' ||
    /exceeds the maximum allowed size|too many index entries|invalid-argument/i.test(msg)
  );
}

interface BatchWriteOp {
  ref: DocumentReference;
  data: Record<string, unknown>;
  merge?: boolean;
}

function buildSyncMetadataOp(tabKey: SyncTabKey, rev?: string): BatchWriteOp {
  const now = Date.now();
  const effectiveRev =
    rev && rev.trim()
      ? `${now}_${rev.slice(0, 64)}`
      : `${now}_${Math.random().toString(36).slice(2, 8)}`;
  return {
    ref: doc(db, 'panels', SYNC_METADATA_DOC_ID),
    data: {
      id: SYNC_METADATA_DOC_ID,
      updatedAtMs: now,
      lastTab: tabKey,
      lastClientId: LOCAL_SYNC_CLIENT_ID,
      tabs: {
        [tabKey]: {
          rev: effectiveRev,
          updatedAtMs: now,
          clientId: LOCAL_SYNC_CLIENT_ID,
        },
      },
    },
    merge: true,
  };
}

function getLastWrittenOverflowSig(key: string): string {
  const mem = lastWrittenOverflowSigCache.get(key);
  if (mem !== undefined) return mem;
  const manifest = readLocalJson<Record<string, string>>(OVERFLOW_SIG_MANIFEST_KEY);
  const stored = manifest?.[key] || '';
  if (stored) lastWrittenOverflowSigCache.set(key, stored);
  return stored;
}

function setLastWrittenOverflowSig(key: string, sig: string): void {
  lastWrittenOverflowSigCache.set(key, sig);
  const manifest = readLocalJson<Record<string, string>>(OVERFLOW_SIG_MANIFEST_KEY) || {};
  manifest[key] = sig;
  writeLocalJson(OVERFLOW_SIG_MANIFEST_KEY, manifest);
}

async function commitBatchWrites(ops: BatchWriteOp[]): Promise<WriteDocResult> {
  if (ops.length === 0) return { ok: true };
  if (isFirestoreQuotaExceeded()) {
    return { ok: false, quotaExceeded: true };
  }
  try {
    let batch = writeBatch(db);
    let batchOpsCount = 0;
    let batchApproxBytes = 0;

    for (const op of ops) {
      const sanitized = sanitizeFirestorePayload(op.data) as Record<string, unknown>;
      const opBytes = getUtf8ByteLength(JSON.stringify(sanitized));
      if (
        batchOpsCount > 0 &&
        (batchOpsCount >= WRITE_BATCH_MAX_OPS ||
          batchApproxBytes + opBytes > WRITE_BATCH_MAX_BYTES)
      ) {
        await batch.commit();
        batch = writeBatch(db);
        batchOpsCount = 0;
        batchApproxBytes = 0;
      }
      const payloadWithTs = {
        ...sanitized,
        updatedAt: serverTimestamp(),
      };
      if (op.merge) {
        batch.set(op.ref, payloadWithTs, { merge: true });
      } else {
        batch.set(op.ref, payloadWithTs);
      }
      batchOpsCount += 1;
      batchApproxBytes += opBytes;
    }

    if (batchOpsCount > 0) {
      await batch.commit();
    }
    return { ok: true };
  } catch (err) {
    if (isQuotaExceededError(err)) {
      markFirestoreQuotaExceeded();
      return { ok: false, quotaExceeded: true, error: err };
    }
    console.warn('Falha ao gravar lote (writeBatch) no Firestore:', err);
    return {
      ok: false,
      isSizeOrInvalidArg: isFirestoreSizeOrInvalidArgError(err),
      error: err,
    };
  }
}

async function writeSingleDocWithStatus(
  ref: DocumentReference,
  payload: Record<string, unknown>,
  syncTabKey?: SyncTabKey,
  syncRev?: string
): Promise<WriteDocResult> {
  const ops: BatchWriteOp[] = [{ ref, data: payload }];
  if (syncTabKey) {
    ops.push(buildSyncMetadataOp(syncTabKey, syncRev));
  }
  return commitBatchWrites(ops);
}

async function writeSingleDocQuietly(
  ref: DocumentReference,
  payload: Record<string, unknown>,
  syncTabKey?: SyncTabKey,
  syncRev?: string
): Promise<boolean> {
  const res = await writeSingleDocWithStatus(ref, payload, syncTabKey, syncRev);
  return res.ok;
}

export function isInvalidLegacyGeneralDemoReport(report: GeneralStockFileRecord): boolean {
  const idLower = (report.id || '').toLowerCase();
  const fileLower = (report.workbook?.fileName || '').toLowerCase();
  const bucketsCount = report.cloudBuckets?.length ?? 0;
  const colL = (report.cloudHeaders?.colL || '').toUpperCase();
  if (idLower.startsWith('geral-demo-') && fileLower === 'exemplo_posicoes_transitorias.xlsx') {
    return true;
  }
  if (
    report.isCloudCompact &&
    fileLower === 'exemplo_posicoes_transitorias.xlsx' &&
    bucketsCount === 0 &&
    colL === 'QUANTIDADE'
  ) {
    return true;
  }
  return false;
}

// ============================================================================
// PICKING / RECEBIMENTO / EXPEDIÇÃO (1 único documento por aba)
// ============================================================================

export function computePickingSnapshotHash(s: SavedSnapshot): string {
  const sheet =
    s.workbook.sheets[s.selectedSheetIndex] ||
    s.workbook.sheets[0];
  const sheetName = sheet?.name || '';
  const isExp = Boolean(
    (s.expedicaoData && typeof s.expedicaoData === 'object') ||
      s.criteria?.positionMatchMode === 'expedicao'
  );
  const expKpiTag = isExp
    ? `t${Math.round(s.expedicaoData?.totalPecas || 0)}_r${s.expedicaoData?.totalRows || 0}`
    : '';
  const hashVersion =
    s.criteria?.positionMatchMode === 'recebimento'
      ? 'recebimento_lmn_v7'
      : isExp
        ? `expedicao_bcdjgk_v7_${expKpiTag}`
        : 'plts_ilpns_packed_v7';
  return [
    hashVersion,
    sanitizeFirestoreId(s.id),
    getSnapshotReportDateKey(s),
    sheetName,
    s.isBaseline ? '1' : '0',
    s.workbook.fileName,
    s.workbook.fileSize,
    s.extractedAtIso || '',
    s.criteria?.positionColLetter || 'C',
    s.criteria?.quantityColLetter || 'L',
    s.criteria?.dateColLetter || 'S',
  ].join(':');
}

function isValidPltKey(val: string | undefined | null): val is string {
  if (!val) return false;
  const trimmed = val.trim();
  if (!trimmed) return false;
  const upper = trimmed.toUpperCase();
  return (
    trimmed !== '-' &&
    trimmed !== '—' &&
    trimmed !== '–' &&
    upper !== 'N/A' &&
    upper !== 'NA' &&
    upper !== 'NULL' &&
    upper !== 'UNDEFINED'
  );
}

function sanitizePackedToken(val: string, maxLen = 64): string {
  return String(val ?? '')
    .replace(/[\t\r\n]+/g, ' ')
    .trim()
    .slice(0, maxLen);
}

function packQtyMap(map: Record<string, number>): string {
  const lines: string[] = [];
  for (const [rawKey, rawQty] of Object.entries(map)) {
    if (!isValidPltKey(rawKey)) continue;
    const key = sanitizePackedToken(rawKey, 64);
    if (!key) continue;
    const qty = Number.isFinite(rawQty) ? Number(rawQty.toFixed(6)) : 0;
    lines.push(`${key}\t${qty}`);
  }
  return lines.join('\n');
}

function unpackQtyMap(
  packed?: string,
  legacy?: Record<string, number>
): Record<string, number> {
  const out: Record<string, number> = {};
  if (typeof packed === 'string' && packed.trim() !== '' && packed.trim() !== '-') {
    const lines = packed.split('\n');
    for (const line of lines) {
      if (!line) continue;
      const tabIdx = line.indexOf('\t');
      if (tabIdx <= 0) continue;
      const code = line.slice(0, tabIdx).trim();
      const qty = Number(line.slice(tabIdx + 1));
      if (!isValidPltKey(code)) continue;
      out[code] = (out[code] || 0) + (Number.isFinite(qty) ? qty : 0);
    }
    return out;
  }
  if (legacy && typeof legacy === 'object') {
    for (const [code, qty] of Object.entries(legacy)) {
      if (!isValidPltKey(code)) continue;
      const clean = code.trim();
      out[clean] = (out[clean] || 0) + (Number.isFinite(qty) ? qty : 0);
    }
  }
  return out;
}

function packPltIlpnsMap(map: Record<string, Record<string, number>>): string {
  const lines: string[] = [];
  for (const [rawPlt, ilpnMap] of Object.entries(map)) {
    if (!isValidPltKey(rawPlt) || !ilpnMap || typeof ilpnMap !== 'object') continue;
    const plt = sanitizePackedToken(rawPlt, 64);
    if (!plt) continue;
    for (const [rawIlpn, rawQty] of Object.entries(ilpnMap)) {
      if (!isValidPltKey(rawIlpn)) continue;
      const ilpn = sanitizePackedToken(rawIlpn, 64);
      if (!ilpn) continue;
      const qty = Number.isFinite(rawQty) ? Number(rawQty.toFixed(6)) : 0;
      lines.push(`${plt}\t${ilpn}\t${qty}`);
    }
  }
  return lines.join('\n');
}

function unpackPltIlpnsMap(
  packed?: string,
  legacy?: Record<string, Record<string, number>>
): Record<string, Record<string, number>> {
  const out: Record<string, Record<string, number>> = {};
  if (typeof packed === 'string' && packed.trim() !== '' && packed.trim() !== '-') {
    const lines = packed.split('\n');
    for (const line of lines) {
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 3) continue;
      const plt = parts[0]?.trim() || '';
      const ilpn = parts[1]?.trim() || '';
      const qty = Number(parts[2]);
      if (!isValidPltKey(plt) || !isValidPltKey(ilpn)) continue;
      if (!out[plt]) out[plt] = {};
      out[plt]![ilpn] = (out[plt]![ilpn] || 0) + (Number.isFinite(qty) ? qty : 0);
    }
    return out;
  }
  if (legacy && typeof legacy === 'object') {
    for (const [plt, childMap] of Object.entries(legacy)) {
      if (!isValidPltKey(plt) || !childMap || typeof childMap !== 'object') continue;
      const cleanPlt = plt.trim();
      for (const [ilpn, qty] of Object.entries(childMap)) {
        if (!isValidPltKey(ilpn)) continue;
        const cleanIlpn = ilpn.trim();
        if (!out[cleanPlt]) out[cleanPlt] = {};
        out[cleanPlt]![cleanIlpn] =
          (out[cleanPlt]![cleanIlpn] || 0) + (Number.isFinite(qty) ? qty : 0);
      }
    }
  }
  return out;
}

export function compactSnapshotForCloud(
  snapshot: SavedSnapshot,
  panelId: string,
  ownerUid: string,
  _isLatest: boolean = false
): CloudSnapshotDoc {
  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
    snapshot.workbook.sheets[0];

  const ext = sheet
    ? extractTransientData(sheet, snapshot.criteria)
    : {
        records: [],
        days: [],
        totalRowsEvaluated: 0,
        ignoredPositions: [],
        ignoredRowCount: 0,
        emptyPositionRowCount: 0,
      };

  const canonicalDateKey = nonEmptyTrimmed(
    getSnapshotReportDateKey(snapshot) || snapshot.extractedDate,
    getTodayIsoDate(),
    20
  );
  const isBase = isBaseline1311Snapshot(snapshot);

  const isRecebimentoMode =
    snapshot.criteria?.positionMatchMode === 'recebimento' ||
    String(panelId || '').toLowerCase().includes('recebimento');

  const isExpedicaoMode =
    snapshot.criteria?.positionMatchMode === 'expedicao' ||
    Boolean(snapshot.expedicaoData) ||
    String(panelId || '').toLowerCase().includes('expedicao');

  if (isExpedicaoMode) {
    const expedicaoSummary = getExpedicaoSummaryFromSnapshot(snapshot);
    if (expedicaoSummary) {
      const rawFileSize = Number(snapshot.workbook.fileSize);
      return {
        id: sanitizeFirestoreId(snapshot.id),
        panelId: sanitizeFirestoreId(panelId).slice(0, 64),
        ownerUid: sanitizeFirestoreId(ownerUid),
        isPublished: true,
        label: nonEmptyTrimmed(snapshot.label || snapshot.workbook.fileName, 'Expedição', 200),
        fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'expedicao.xlsx', 200),
        fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
        extension: nonEmptyTrimmed(snapshot.workbook.extension, 'xlsx', 20),
        sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
        hasDetectedHeader: Boolean(sheet?.hasDetectedHeader ?? true),
        extractedDate: canonicalDateKey,
        extractedAtIso: nonEmptyTrimmed(snapshot.extractedAtIso, new Date().toISOString(), 50),
        isBaseline: isBase,
        positionColLetter: 'D',
        quantityColLetter: 'J',
        dateColLetter: 'S',
        records: [],
        expedicaoData: expedicaoSummary,
      };
    }
  }

  // Agrupa 100% das linhas por Local (Coluna C) + Data (Coluna S),
  // acumulando TODOS os PLTs distintos da Coluna P (Parent LPN ID) e todas as ILPNs da Coluna E
  // (No modo Recebimento, acumula diretamente Colunas L, M e N sem payload extra de PLT/ILPN)
  const groupedMap = new Map<
    string,
    {
      d: string;
      l: string;
      s: number;
      c: boolean;
      p: string;
      f: TransientFamily;
      q: number;
      a: number;
      av: number;
      n: number;
      r: number;
      plts: Record<string, number>;
      ilpns: Record<string, number>;
      pltIlpns: Record<string, Record<string, number>>;
      commodities: Set<string>;
      departments: Set<string>;
      users: Set<string>;
      pltMeta: Record<string, { commodities: Set<string>; departments: Set<string>; users: Set<string> }>;
      ilpnMeta: Record<string, { commodities: Set<string>; departments: Set<string>; users: Set<string> }>;
    }
  >();

  for (const rec of ext.records) {
    const qty = Number.isFinite(rec.quantity) ? rec.quantity : 0;
    const allocQty = Number.isFinite(rec.allocatedQty) ? (rec.allocatedQty as number) : 0;
    const allocatableQty = Number.isFinite(rec.allocatableQty)
      ? (rec.allocatableQty as number)
      : Math.max(0, qty - allocQty);
    const dateKey = nonEmptyTrimmed(rec.dateKey, 'SEM_DATA', 32);
    const dateLabel = nonEmptyTrimmed(rec.dateLabel, rec.dateKey || 'Sem data', 32);
    const localCode = nonEmptyTrimmed(rec.normalizedCode, rec.family, 48);
    const groupKey = `${localCode}__${dateKey}`;

    let entry = groupedMap.get(groupKey);
    if (!entry) {
      entry = {
        d: dateKey,
        l: dateLabel,
        s: Number.isFinite(rec.dateSortValue) ? rec.dateSortValue : 0,
        c: Boolean(rec.isCalendarDate),
        p: localCode,
        f: rec.family,
        q: 0,
        a: 0,
        av: 0,
        n: 0,
        r: Number.isFinite(rec.rowNumber) ? rec.rowNumber : 1,
        plts: {},
        ilpns: {},
        pltIlpns: {},
        commodities: new Set<string>(),
        departments: new Set<string>(),
        users: new Set<string>(),
        pltMeta: {},
        ilpnMeta: {},
      };
      groupedMap.set(groupKey, entry);
    }

    entry.q += qty;
    entry.a += allocQty;
    entry.av += allocatableQty;
    entry.n += 1;
    if (Number.isFinite(rec.rowNumber) && rec.rowNumber < entry.r) {
      entry.r = rec.rowNumber;
    }

    if (isRecebimentoMode) {
      continue;
    }

    const safeIlpn = isValidPltKey(rec.ilpn) ? nonEmptyTrimmed(rec.ilpn, '', 64) : '';
    const safeCommodity = isValidPltKey(rec.commodity)
      ? sanitizePackedToken(rec.commodity, 48)
      : '';
    const safeDepartment = isValidPltKey(rec.department)
      ? sanitizePackedToken(rec.department, 48)
      : '';
    const safeUser = isValidPltKey(rec.user)
      ? sanitizePackedToken(rec.user, 48)
      : '';

    if (safeCommodity) entry.commodities.add(safeCommodity);
    if (safeDepartment) entry.departments.add(safeDepartment);
    if (safeUser) entry.users.add(safeUser);

    if (rec.plts && typeof rec.plts === 'object') {
      for (const [rawCode, rawQty] of Object.entries(rec.plts)) {
        if (!isValidPltKey(rawCode)) continue;
        const safeCode = nonEmptyTrimmed(rawCode, '', 64);
        if (!safeCode) continue;
        const pQty = Number.isFinite(rawQty) ? rawQty : 0;
        entry.plts[safeCode] = (entry.plts[safeCode] || 0) + pQty;
      }
    } else if (isValidPltKey(rec.plt)) {
      const safeCode = nonEmptyTrimmed(rec.plt, '', 64);
      if (safeCode) {
        entry.plts[safeCode] = (entry.plts[safeCode] || 0) + qty;
        if (safeCommodity || safeDepartment || safeUser) {
          if (!entry.pltMeta[safeCode]) {
            entry.pltMeta[safeCode] = { commodities: new Set(), departments: new Set(), users: new Set() };
          }
          if (safeCommodity) entry.pltMeta[safeCode]!.commodities.add(safeCommodity);
          if (safeDepartment) entry.pltMeta[safeCode]!.departments.add(safeDepartment);
          if (safeUser) entry.pltMeta[safeCode]!.users.add(safeUser);
        }
        if (safeIlpn) {
          if (!entry.pltIlpns[safeCode]) entry.pltIlpns[safeCode] = {};
          entry.pltIlpns[safeCode]![safeIlpn] = (entry.pltIlpns[safeCode]![safeIlpn] || 0) + qty;
        }
      }
    } else if (safeIlpn) {
      entry.ilpns[safeIlpn] = (entry.ilpns[safeIlpn] || 0) + qty;
    }

    if (safeIlpn && (safeCommodity || safeDepartment || safeUser)) {
      if (!entry.ilpnMeta[safeIlpn]) {
        entry.ilpnMeta[safeIlpn] = { commodities: new Set(), departments: new Set(), users: new Set() };
      }
      if (safeCommodity) entry.ilpnMeta[safeIlpn]!.commodities.add(safeCommodity);
      if (safeDepartment) entry.ilpnMeta[safeIlpn]!.departments.add(safeDepartment);
      if (safeUser) entry.ilpnMeta[safeIlpn]!.users.add(safeUser);
    }
  }

  const joinMetaSet = (set: Set<string>): string => {
    if (set.size === 0) return '';
    return Array.from(set)
      .sort((a, b) => a.localeCompare(b, 'pt-BR'))
      .join(' / ')
      .slice(0, 80);
  };

  const records: CloudCompactRecord[] = Array.from(groupedMap.values()).map((entry) => {
    const compactRec: CloudCompactRecord = {
      d: entry.d,
      l: entry.l,
      s: entry.s,
      c: entry.c,
      p: entry.p,
      f: entry.f,
      q: entry.q,
      n: entry.n,
      r: entry.r,
    };
    if (isRecebimentoMode) {
      compactRec.a = entry.a;
      compactRec.av = entry.av;
      return compactRec;
    }
    const packedPlts = packQtyMap(entry.plts);
    if (packedPlts) {
      compactRec.pltsP = packedPlts;
    }
    const packedIlpns = packQtyMap(entry.ilpns);
    if (packedIlpns) {
      compactRec.ilpnsP = packedIlpns;
    }
    const packedPltIlpns = packPltIlpnsMap(entry.pltIlpns);
    if (packedPltIlpns) {
      compactRec.pltIlpnsP = packedPltIlpns;
    }

    const metaLines: string[] = [];
    const recC = joinMetaSet(entry.commodities);
    const recD = joinMetaSet(entry.departments);
    const recU = joinMetaSet(entry.users);
    if (recC || recD || recU) {
      metaLines.push(recU ? `G\t${recC}\t${recD}\t${recU}` : `G\t${recC}\t${recD}`);
    }
    for (const [code, m] of Object.entries(entry.pltMeta)) {
      const mc = joinMetaSet(m.commodities);
      const md = joinMetaSet(m.departments);
      const mu = joinMetaSet(m.users);
      if ((mc && mc !== recC) || (md && md !== recD) || (mu && mu !== recU)) {
        metaLines.push(mu ? `P\t${code}\t${mc}\t${md}\t${mu}` : `P\t${code}\t${mc}\t${md}`);
      }
    }
    for (const [code, m] of Object.entries(entry.ilpnMeta)) {
      const mc = joinMetaSet(m.commodities);
      const md = joinMetaSet(m.departments);
      const mu = joinMetaSet(m.users);
      if ((mc && mc !== recC) || (md && md !== recD) || (mu && mu !== recU)) {
        metaLines.push(mu ? `I\t${code}\t${mc}\t${md}\t${mu}` : `I\t${code}\t${mc}\t${md}`);
      }
    }
    if (metaLines.length > 0) {
      compactRec.metaP = metaLines.join('\n');
    }
    return compactRec;
  });

  const rawFileSize = Number(snapshot.workbook.fileSize);
  return {
    id: sanitizeFirestoreId(snapshot.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid),
    isPublished: true,
    label: nonEmptyTrimmed(snapshot.label || snapshot.workbook.fileName, 'Planilha', 200),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'planilha.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(snapshot.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    hasDetectedHeader: Boolean(sheet?.hasDetectedHeader ?? true),
    extractedDate: canonicalDateKey,
    extractedAtIso: nonEmptyTrimmed(snapshot.extractedAtIso, new Date().toISOString(), 50),
    isBaseline: isBase,
    positionColLetter: nonEmptyTrimmed(snapshot.criteria.positionColLetter, 'C', 10),
    quantityColLetter: nonEmptyTrimmed(snapshot.criteria.quantityColLetter, 'L', 10),
    dateColLetter: nonEmptyTrimmed(snapshot.criteria.dateColLetter, 'S', 10),
    records,
  };
}

function packRecordsKpiTsv(records: CloudCompactRecord[]): string {
  const grouped = new Map<
    string,
    {
      d: string;
      l: string;
      s: number;
      c: boolean;
      p: string;
      f: TransientFamily;
      q: number;
      a: number;
      av: number;
      n: number;
      r: number;
    }
  >();

  for (const rec of records) {
    const d = sanitizePackedToken(rec.d || 'SEM_DATA', 32) || 'SEM_DATA';
    const p = sanitizePackedToken(rec.p || rec.f, 48) || rec.f;
    const key = `${p}__${d}__${rec.f}`;
    const qty = Number.isFinite(rec.q) ? rec.q : 0;
    const alloc = Number.isFinite(rec.a) ? (rec.a as number) : 0;
    const allocatable = Number.isFinite(rec.av) ? (rec.av as number) : 0;
    const cnt = Number.isFinite(rec.n) ? rec.n : 1;
    const rowNum = Number.isFinite(rec.r) ? (rec.r as number) : 1;

    const ex = grouped.get(key);
    if (ex) {
      ex.q += qty;
      ex.a += alloc;
      ex.av += allocatable;
      ex.n += cnt;
      if (rowNum < ex.r) ex.r = rowNum;
    } else {
      grouped.set(key, {
        d,
        l: sanitizePackedToken(rec.l || d, 32) || d,
        s: Number.isFinite(rec.s) ? rec.s : 0,
        c: Boolean(rec.c),
        p,
        f: rec.f,
        q: qty,
        a: alloc,
        av: allocatable,
        n: cnt,
        r: rowNum,
      });
    }
  }

  const lines: string[] = [];
  for (const e of grouped.values()) {
    const q = Math.round(e.q * 10000) / 10000;
    const a = Math.round(e.a * 10000) / 10000;
    const av = Math.round(e.av * 10000) / 10000;
    lines.push(
      `${e.d}\t${e.l}\t${e.s}\t${e.c ? '1' : '0'}\t${e.p}\t${e.f}\t${q}\t${a}\t${av}\t${e.n}\t${e.r}`
    );
  }
  return lines.join('\n');
}

function unpackRecordsKpiTsv(packed?: string): CloudCompactRecord[] {
  if (typeof packed !== 'string' || !packed.trim() || packed.trim() === '-') {
    return [];
  }
  const out: CloudCompactRecord[] = [];
  for (const line of packed.split('\n')) {
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length < 10) continue;
    const d = (parts[0] || 'SEM_DATA').trim();
    const l = (parts[1] || d).trim();
    const s = Number(parts[2]) || 0;
    const c = parts[3] === '1';
    const p = (parts[4] || '').trim();
    const f = ((parts[5] || 'RUA').trim() || 'RUA') as TransientFamily;
    const q = Number(parts[6]) || 0;
    const a = Number(parts[7]) || 0;
    const av = Number(parts[8]) || 0;
    const n = Number(parts[9]) || 1;
    const r = parts[10] !== undefined ? Number(parts[10]) || 1 : 1;
    const rec: CloudCompactRecord = { d, l, s, c, p, f, q, n, r };
    if (a !== 0 || av !== 0) {
      rec.a = a;
      rec.av = av;
    }
    out.push(rec);
  }
  return out;
}

function resolveCloudSnapshotRecords(data: CloudSnapshotDoc): CloudCompactRecord[] {
  if (typeof data.recordsJ === 'string' && data.recordsJ.trim() !== '' && data.recordsJ.trim() !== '-') {
    try {
      const parsed = JSON.parse(data.recordsJ);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed as CloudCompactRecord[];
      }
    } catch {
      // fall back to legacy/packed fields
    }
  }
  if (Array.isArray(data.records) && data.records.length > 0) {
    return data.records;
  }
  if (typeof data.recordsP === 'string' && data.recordsP.trim() !== '' && data.recordsP.trim() !== '-') {
    return unpackRecordsKpiTsv(data.recordsP);
  }
  return [];
}

function emptyCell(): ParsedCell {
  return { raw: null, formatted: '', type: 'z' };
}

function textCell(val: string): ParsedCell {
  return { raw: val, formatted: val, type: 's' };
}

function numCell(val: number): ParsedCell {
  return { raw: val, formatted: String(val), type: 'n' };
}

export function rehydrateCloudSnapshot(data: CloudSnapshotDoc): SavedSnapshot {
  const resolvedRecords = resolveCloudSnapshotRecords(data);
  const panelLower = String(data.panelId || '').toLowerCase();
  const isRecebimentoPanel =
    panelLower === 'recebimento' ||
    panelLower.includes('recebimento') ||
    panelLower.endsWith('_recebimento') ||
    panelLower.endsWith('_tab_recebimento');

  const isExpedicaoPanel =
    panelLower === 'expedicao' ||
    panelLower.includes('expedicao') ||
    panelLower.endsWith('_expedicao') ||
    panelLower.endsWith('_tab_expedicao');

  const isSorterMode =
    !isRecebimentoPanel &&
    !isExpedicaoPanel &&
    (panelLower === 'sorter' ||
      panelLower.endsWith('_sorter') ||
      resolvedRecords.some((r) => r.p === 'COLUNA C VAZIA'));

  const posIdx = colLetterToIndex(isRecebimentoPanel ? 'C' : data.positionColLetter || 'C');
  const qtyIdx = colLetterToIndex(isRecebimentoPanel ? 'L' : data.quantityColLetter || 'L');
  const dateIdx = colLetterToIndex(isRecebimentoPanel ? 'S' : data.dateColLetter || 'S');
  const colCount = Math.max(posIdx + 1, qtyIdx + 1, dateIdx + 1, 20);

  const headerRow: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
  headerRow[0] = textCell('ID_REGISTRO');
  headerRow[1] = textCell('DEPOSITO');
  headerRow[posIdx] = textCell('POSICAO');
  headerRow[qtyIdx] = textCell(isRecebimentoPanel ? 'ON HAND' : 'QUANTIDADE');
  if (isRecebimentoPanel) {
    headerRow[12] = textCell('ALLOCATED');
    headerRow[13] = textCell('QTY ALOCAVEL');
  }
  headerRow[dateIdx] = textCell('DATA_SALDO');
  headerRow[4] = textCell('ILPN');
  headerRow[6] = textCell('COMMODITIES');
  headerRow[10] = textCell('DEPARTAMENTO');
  headerRow[15] = textCell('Parent LPN ID');
  headerRow[19] = textCell('USUARIO');

  const rows: ParsedCell[][] = [headerRow];

  const parseMetaP = (metaP?: string) => {
    let recComm = '';
    let recDept = '';
    let recUser = '';
    const pltMeta: Record<string, { comm: string; dept: string; user: string }> = {};
    const ilpnMeta: Record<string, { comm: string; dept: string; user: string }> = {};
    if (typeof metaP === 'string' && metaP.trim() !== '' && metaP.trim() !== '-') {
      for (const line of metaP.split('\n')) {
        if (!line) continue;
        const parts = line.split('\t');
        const kind = parts[0];
        if (kind === 'G') {
          recComm = (parts[1] || '').trim();
          recDept = (parts[2] || '').trim();
          recUser = (parts[3] || '').trim();
        } else if (kind === 'P' && parts.length >= 3) {
          const code = (parts[1] || '').trim();
          if (code) {
            pltMeta[code] = {
              comm: (parts[2] || '').trim(),
              dept: (parts[3] || '').trim(),
              user: (parts[4] || '').trim(),
            };
          }
        } else if (kind === 'I' && parts.length >= 3) {
          const code = (parts[1] || '').trim();
          if (code) {
            ilpnMeta[code] = {
              comm: (parts[2] || '').trim(),
              dept: (parts[3] || '').trim(),
              user: (parts[4] || '').trim(),
            };
          }
        }
      }
    }
    return { recComm, recDept, recUser, pltMeta, ilpnMeta };
  };

  const buildRow = (
    rec: CloudCompactRecord,
    qtyValue: number,
    pltCode?: string,
    ilpnCode?: string,
    allocatedValue?: number,
    allocatableValue?: number,
    commodityValue?: string,
    departmentValue?: string,
    userValue?: string
  ): ParsedCell[] => {
    const row: ParsedCell[] = Array.from({ length: colCount }, () => emptyCell());
    row[posIdx] = isSorterMode ? emptyCell() : textCell(rec.p);
    row[qtyIdx] = numCell(Number.isFinite(qtyValue) ? qtyValue : 0);
    if (isRecebimentoPanel) {
      const safeAlloc = Number.isFinite(allocatedValue) ? (allocatedValue as number) : 0;
      const safeAllocatable = Number.isFinite(allocatableValue)
        ? (allocatableValue as number)
        : Math.max(0, (Number.isFinite(qtyValue) ? qtyValue : 0) - safeAlloc);
      row[12] = numCell(safeAlloc);
      row[13] = numCell(safeAllocatable);
    }
    if (rec.d !== 'SEM_DATA') {
      const normalizedDateText =
        rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d) ? formatIsoDatePtBr(rec.d) : rec.l;
      if (normalizedDateText) {
        row[dateIdx] = textCell(normalizedDateText);
      }
    }
    if (ilpnCode) {
      row[4] = textCell(ilpnCode);
    }
    if (commodityValue) {
      row[6] = textCell(commodityValue);
    }
    if (departmentValue) {
      row[10] = textCell(departmentValue);
    }
    if (pltCode) {
      row[15] = textCell(pltCode);
    }
    if (userValue) {
      row[19] = textCell(userValue);
    }
    return row;
  };

  for (const rec of resolvedRecords) {
    const totalQty = Number.isFinite(rec.q) ? rec.q : 0;
    if (totalQty < 0) continue;

    if (isRecebimentoPanel) {
      const allocVal = Number.isFinite(rec.a) ? (rec.a as number) : 0;
      const allocatableVal = Number.isFinite(rec.av)
        ? (rec.av as number)
        : Math.max(0, totalQty - allocVal);
      rows.push(buildRow(rec, totalQty, undefined, undefined, allocVal, allocatableVal));
      continue;
    }

    const decodedPlts = unpackQtyMap(rec.pltsP, rec.plts);
    const decodedIlpns = unpackQtyMap(rec.ilpnsP, rec.ilpns);
    const decodedPltIlpns = unpackPltIlpnsMap(rec.pltIlpnsP, rec.pltIlpns);
    const meta = parseMetaP(rec.metaP);

    const resolveMeta = (pltCode?: string, ilpnCode?: string) => {
      const ilpnM = ilpnCode ? meta.ilpnMeta[ilpnCode] : undefined;
      const pltM = pltCode ? meta.pltMeta[pltCode] : undefined;
      return {
        comm: (ilpnM && ilpnM.comm) || (pltM && pltM.comm) || meta.recComm || undefined,
        dept: (ilpnM && ilpnM.dept) || (pltM && pltM.dept) || meta.recDept || undefined,
        user: (ilpnM && ilpnM.user) || (pltM && pltM.user) || meta.recUser || undefined,
      };
    };

    const pltEntries = Object.entries(decodedPlts);
    const directIlpnEntries = Object.entries(decodedIlpns);

    if (pltEntries.length > 0 || directIlpnEntries.length > 0) {
      let emittedSum = 0;

      for (const [pltCode, pltQtyRaw] of pltEntries) {
        const pltQty = Number.isFinite(pltQtyRaw) ? pltQtyRaw : 0;
        if (pltQty < 0) continue;
        const cleanPlt = pltCode.trim();
        const childIlpnMap = decodedPltIlpns[pltCode] || decodedPltIlpns[cleanPlt];
        const childEntries =
          childIlpnMap && typeof childIlpnMap === 'object'
            ? Object.entries(childIlpnMap).filter(([code]) => isValidPltKey(code))
            : [];

        if (childEntries.length > 0) {
          let childSum = 0;
          for (const [ilpnCode, ilpnQtyRaw] of childEntries) {
            const ilpnQty = Number.isFinite(ilpnQtyRaw) ? ilpnQtyRaw : 0;
            if (ilpnQty < 0) continue;
            childSum += ilpnQty;
            emittedSum += ilpnQty;
            const cleanIlpn = ilpnCode.trim();
            const m = resolveMeta(cleanPlt, cleanIlpn);
            rows.push(
              buildRow(rec, ilpnQty, cleanPlt, cleanIlpn, undefined, undefined, m.comm, m.dept, m.user)
            );
          }
          const pltRemainder = pltQty - childSum;
          if (pltRemainder > 1e-6) {
            emittedSum += pltRemainder;
            const m = resolveMeta(cleanPlt);
            rows.push(
              buildRow(
                rec,
                Number(pltRemainder.toFixed(6)),
                cleanPlt,
                undefined,
                undefined,
                undefined,
                m.comm,
                m.dept,
                m.user
              )
            );
          }
        } else {
          emittedSum += pltQty;
          const m = resolveMeta(cleanPlt);
          rows.push(buildRow(rec, pltQty, cleanPlt, undefined, undefined, undefined, m.comm, m.dept, m.user));
        }
      }

      for (const [ilpnCode, ilpnQtyRaw] of directIlpnEntries) {
        const ilpnQty = Number.isFinite(ilpnQtyRaw) ? ilpnQtyRaw : 0;
        if (ilpnQty < 0) continue;
        emittedSum += ilpnQty;
        const cleanIlpn = ilpnCode.trim();
        const m = resolveMeta(undefined, cleanIlpn);
        rows.push(buildRow(rec, ilpnQty, undefined, cleanIlpn, undefined, undefined, m.comm, m.dept, m.user));
      }

      const remainder = totalQty - emittedSum;
      if (remainder > 1e-6) {
        const m = resolveMeta();
        rows.push(
          buildRow(
            rec,
            Number(remainder.toFixed(6)),
            undefined,
            undefined,
            undefined,
            undefined,
            m.comm,
            m.dept,
            m.user
          )
        );
      }
    } else {
      const pCode = isValidPltKey(rec.pl) ? rec.pl.trim() : undefined;
      const iCode = rec.il || undefined;
      const m = resolveMeta(pCode, iCode);
      rows.push(buildRow(rec, totalQty, pCode, iCode, undefined, undefined, m.comm, m.dept, m.user));
    }
  }

  let trueMaxCalendarDate: string | null = null;
  for (const rec of resolvedRecords) {
    if (rec.c && /^\d{4}-\d{2}-\d{2}$/.test(rec.d)) {
      if (trueMaxCalendarDate === null || rec.d > trueMaxCalendarDate) {
        trueMaxCalendarDate = rec.d;
      }
    }
  }

  // Always preserve Data do Relatório from filename first, then stored extractedDate (never shift by D-1)
  const resolvedReportDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.extractedDate)
      ? data.extractedDate
      : null) ||
    trueMaxCalendarDate ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: rows.length,
    colCount,
    rows,
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: trueMaxCalendarDate || resolvedReportDate,
  };

  const criteria: CriteriaConfig = {
    positionColLetter: isRecebimentoPanel ? 'C' : data.positionColLetter || 'C',
    quantityColLetter: isRecebimentoPanel ? 'L' : data.quantityColLetter || 'L',
    dateColLetter: isRecebimentoPanel ? 'S' : data.dateColLetter || 'S',
    hasHeaderRow: true,
    positionMatchMode: isRecebimentoPanel
      ? 'recebimento'
      : isExpedicaoPanel
        ? 'expedicao'
        : isSorterMode
          ? 'empty_col_c'
          : 'transient',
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

  const rawExp = data.expedicaoData as unknown;
  let cleanExpedicaoData: ExpedicaoCloudSummary | undefined = undefined;
  if (rawExp && typeof rawExp === 'object') {
    const src = rawExp as ExpedicaoCloudSummary;
    const rawPacked = typeof src.packedRows === 'string' ? src.packedRows : '';
    const packedRows = rawPacked.trim() === '-' ? '' : rawPacked;
    const rawMeta = typeof src.pltMetaPacked === 'string' ? src.pltMetaPacked : undefined;
    const pltMetaPacked =
      rawMeta !== undefined && rawMeta.trim() !== '' && rawMeta.trim() !== '-'
        ? rawMeta
        : undefined;
    const rawMaxDate = typeof src.maxDateIso === 'string' ? src.maxDateIso.trim() : '';
    const maxDateIso = /^\d{4}-\d{2}-\d{2}$/.test(rawMaxDate) ? rawMaxDate : undefined;
    const rawDateCol = typeof src.dateColLetter === 'string' ? src.dateColLetter.trim() : '';
    const dateColLetter = rawDateCol && rawDateCol !== '-' ? rawDateCol : undefined;
    const rowFormat =
      src.rowFormat === 'v3_destinos' || src.rowFormat === 'v2_grouped'
        ? src.rowFormat
        : undefined;
    const detailMeta =
      src.detailMeta &&
      typeof src.detailMeta === 'object' &&
      Number(src.detailMeta.chunkCount) > 0 &&
      typeof src.detailMeta.docPrefix === 'string' &&
      src.detailMeta.docPrefix.trim() !== '' &&
      src.detailMeta.docPrefix.trim() !== '-'
        ? src.detailMeta
        : undefined;
    cleanExpedicaoData = {
      ...src,
      packedRows,
      rowFormat,
      ...(pltMetaPacked !== undefined ? { pltMetaPacked } : { pltMetaPacked: undefined }),
      ...(maxDateIso !== undefined ? { maxDateIso } : { maxDateIso: undefined }),
      ...(dateColLetter !== undefined ? { dateColLetter } : { dateColLetter: undefined }),
      ...(detailMeta !== undefined ? { detailMeta } : { detailMeta: undefined }),
    };
  }

  const cleanIsBaseline =
    typeof data.isBaseline === 'boolean' ? data.isBaseline : undefined;

  return {
    id: data.id,
    label: data.label,
    extractedDate: resolvedReportDate,
    extractedAtIso: data.extractedAtIso,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.extractedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    criteria,
    isBaseline: cleanIsBaseline || undefined,
    ...(cleanExpedicaoData ? { expedicaoData: cleanExpedicaoData } : {}),
  };
}

export function hydrateSnapshotsBundle(
  bundle: CloudTabSnapshotsBundleDoc | null,
  extraOverflowSnapshots?: CloudSnapshotDoc[]
): CloudPanelLoadResult {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return {
      exists: false,
      isPublished: false,
      ownerUid: null,
      baselineSnapshotId: '',
      latestSnapshotId: '',
      snapshots: [],
    };
  }
  const combinedRaw = [
    ...(Array.isArray(extraOverflowSnapshots) ? extraOverflowSnapshots : []),
    ...bundle.snapshots,
  ];
  const rehydrated = combinedRaw.map((item) => rehydrateCloudSnapshot(item));
  const deduped = deduplicateSnapshotsByReportDate(rehydrated);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    formatVersion: bundle.formatVersion,
    baselineSnapshotId: bundle.baselineSnapshotId || '',
    latestSnapshotId: bundle.latestSnapshotId || '',
    snapshots: sortSnapshotsChronologically(deduped),
    deletedIds: Array.isArray(bundle.deletedIds) ? bundle.deletedIds : undefined,
    clearedAtIso: bundle.clearedAtIso,
  };
}

function stripIlpnsFromSnapshot(snap: CloudSnapshotDoc): CloudSnapshotDoc {
  return {
    ...snap,
    records: snap.records.map(
      ({
        ilpns: _ilpns,
        pltIlpns: _pltIlpns,
        ilpnsP: _ilpnsP,
        pltIlpnsP: _pltIlpnsP,
        metaP: _metaP,
        il: _il,
        ...rest
      }) => rest
    ),
  };
}

function stripPltsFromSnapshot(snap: CloudSnapshotDoc): CloudSnapshotDoc {
  return {
    ...snap,
    records: snap.records.map(
      ({
        plts: _plts,
        ilpns: _ilpns,
        pltIlpns: _pltIlpns,
        pltsP: _pltsP,
        ilpnsP: _ilpnsP,
        pltIlpnsP: _pltIlpnsP,
        metaP: _metaP,
        pl: _pl,
        il: _il,
        ...rest
      }) => rest
    ),
  };
}

function compactSnapshotByFamily(
  snap: CloudSnapshotDoc,
  preservePlts: boolean
): CloudSnapshotDoc {
  const famMap = new Map<string, { rec: CloudCompactRecord; pltsAcc: Record<string, number> }>();
  for (const r of snap.records) {
    const k = `${r.d}__${r.f}`;
    const ex = famMap.get(k);
    const rowPlts = preservePlts ? unpackQtyMap(r.pltsP, r.plts) : {};
    if (preservePlts && Object.keys(rowPlts).length === 0 && isValidPltKey(r.pl)) {
      rowPlts[r.pl.trim()] = r.q;
    }

    if (ex) {
      ex.rec.q += r.q;
      ex.rec.n += r.n;
      if (preservePlts) {
        for (const [code, pQty] of Object.entries(rowPlts)) {
          ex.pltsAcc[code] = (ex.pltsAcc[code] || 0) + pQty;
        }
      }
    } else {
      const {
        plts: _plts,
        pltsP: _pltsP,
        pl: _pl,
        il: _il,
        ilpns: _ilpns,
        ilpnsP: _ilpnsP,
        pltIlpns: _pltIlpns,
        pltIlpnsP: _pltIlpnsP,
        ...base
      } = r;
      famMap.set(k, {
        rec: { ...base, p: r.f },
        pltsAcc: preservePlts ? { ...rowPlts } : {},
      });
    }
  }
  const records: CloudCompactRecord[] = [];
  for (const { rec, pltsAcc } of famMap.values()) {
    if (preservePlts) {
      const packed = packQtyMap(pltsAcc);
      if (packed) rec.pltsP = packed;
    }
    records.push(rec);
  }
  return { ...snap, records };
}

const SNAPSHOT_OVERFLOW_CHUNK_MAX_BYTES = 560_000;
const PICKING_RECORDS_INLINE_MAX_BYTES = 180_000;
const PICKING_RECORDS_MANIFEST_KEY = 'transitolog_picking_records_manifest_v1';
const pickingRecordsChunkSessionCache = new Map<string, CloudCompactRecord[]>();
const snapshotOverflowSessionCache = new Map<string, CloudSnapshotDoc[]>();

function fitSingleSnapshotToByteBudget(
  snap: CloudSnapshotDoc,
  tab: 'picking' | 'recebimento' | 'expedicao',
  maxBytes: number
): CloudSnapshotDoc {
  if (fitsWithinByteLimit(snap, maxBytes)) return snap;

  if (tab === 'expedicao' && snap.expedicaoData) {
    const overheadBytes = getUtf8ByteLength(
      JSON.stringify({
        ...snap,
        expedicaoData: { ...snap.expedicaoData, packedRows: '' },
      })
    );
    const maxChars = Math.max(0, Math.floor((maxBytes - overheadBytes - 8_000) * 0.85));
    const trimmed: CloudSnapshotDoc = {
      ...snap,
      expedicaoData: trimExpedicaoSummaryToCharLimit(snap.expedicaoData, maxChars),
    };
    if (fitsWithinByteLimit(trimmed, maxBytes)) return trimmed;
    const stripped: CloudSnapshotDoc = {
      ...snap,
      expedicaoData: {
        ...snap.expedicaoData,
        packedRows: '',
        ...(snap.expedicaoData.pltMetaPacked !== undefined ? { pltMetaPacked: '' } : {}),
      },
    };
    if (fitsWithinByteLimit(stripped, maxBytes)) return stripped;
  }

  // If recordsJ was inline and still exceeded budget, downgrade to compact KPI recordsP
  const resolved = resolveCloudSnapshotRecords(snap);
  if (snap.recordsJ) {
    const kpiOnly: CloudSnapshotDoc = {
      ...snap,
      records: [],
      recordsJ: undefined,
      recordsP: snap.recordsP || packRecordsKpiTsv(resolved),
    };
    if (fitsWithinByteLimit(kpiOnly, maxBytes)) return kpiOnly;
  }

  const baseForShrink: CloudSnapshotDoc = { ...snap, records: resolved, recordsJ: undefined };
  const withoutMeta: CloudSnapshotDoc = {
    ...baseForShrink,
    records: baseForShrink.records.map(({ metaP: _metaP, ...rest }) => rest),
  };
  if (fitsWithinByteLimit(withoutMeta, maxBytes)) {
    return {
      ...withoutMeta,
      records: [],
      recordsJ: JSON.stringify(withoutMeta.records),
    };
  }

  const withoutPltIlpns: CloudSnapshotDoc = {
    ...withoutMeta,
    records: withoutMeta.records.map(
      ({ pltIlpns: _pltIlpns, pltIlpnsP: _pltIlpnsP, ...rest }) => rest
    ),
  };
  if (fitsWithinByteLimit(withoutPltIlpns, maxBytes)) {
    return {
      ...withoutPltIlpns,
      records: [],
      recordsJ: JSON.stringify(withoutPltIlpns.records),
    };
  }

  const withoutIlpns = stripIlpnsFromSnapshot(withoutPltIlpns);
  const kpiPacked: CloudSnapshotDoc = {
    ...withoutIlpns,
    records: [],
    recordsJ: undefined,
    recordsP: packRecordsKpiTsv(withoutIlpns.records),
  };
  if (fitsWithinByteLimit(kpiPacked, maxBytes)) return kpiPacked;

  const famOnly = compactSnapshotByFamily(withoutIlpns, false);
  return {
    ...famOnly,
    records: [],
    recordsJ: undefined,
    recordsP: packRecordsKpiTsv(famOnly.records),
  };
}

function splitSnapshotsBundleWithOverflow(
  bundle: CloudTabSnapshotsBundleDoc,
  limitBytes: number = MAX_DOC_BYTES
): {
  mainBundle: CloudTabSnapshotsBundleDoc;
  overflowChunks: CloudSnapshotDoc[][];
} {
  const direct: CloudTabSnapshotsBundleDoc = {
    ...bundle,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(direct, limitBytes)) {
    return { mainBundle: direct, overflowChunks: [] };
  }

  const latestIdx = bundle.snapshots.length - 1;
  // Ensure every individual snapshot fits safely within a single chunk budget while preserving 100% of snapshots
  const normalizedSnapshots = bundle.snapshots.map((snap, idx) => {
    const budget =
      idx === latestIdx
        ? Math.min(limitBytes - 40_000, MAX_DOC_BYTES - 40_000)
        : SNAPSHOT_OVERFLOW_CHUNK_MAX_BYTES - 20_000;
    return fitSingleSnapshotToByteBudget(snap, bundle.tab, Math.max(200_000, budget));
  });

  const normalizedBundle: CloudTabSnapshotsBundleDoc = {
    ...bundle,
    snapshots: normalizedSnapshots,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(normalizedBundle, limitBytes)) {
    return { mainBundle: normalizedBundle, overflowChunks: [] };
  }

  // Keep newest snapshots in main doc, spill ALL older snapshots into overflow subcollection chunks (ZERO snapshots dropped!)
  const mainSnapshots: CloudSnapshotDoc[] = [];
  let splitIdx = normalizedSnapshots.length;
  for (let i = normalizedSnapshots.length - 1; i >= 0; i--) {
    const candidateMain = [normalizedSnapshots[i]!, ...mainSnapshots];
    const testDoc: CloudTabSnapshotsBundleDoc = {
      ...bundle,
      snapshots: candidateMain,
      overflowChunkCount: 1,
      overflowSig: '00000000000000000000000000000000',
    };
    if (fitsWithinByteLimit(testDoc, limitBytes) || mainSnapshots.length === 0) {
      mainSnapshots.unshift(normalizedSnapshots[i]!);
      splitIdx = i;
    } else {
      break;
    }
  }

  const olderSnapshots = normalizedSnapshots.slice(0, splitIdx);
  const overflowChunks: CloudSnapshotDoc[][] = [];
  let currentChunk: CloudSnapshotDoc[] = [];

  for (const snap of olderSnapshots) {
    const safeSnap = fitSingleSnapshotToByteBudget(
      snap,
      bundle.tab,
      SNAPSHOT_OVERFLOW_CHUNK_MAX_BYTES - 20_000
    );
    const candidateChunk = [...currentChunk, safeSnap];
    if (
      currentChunk.length > 0 &&
      (candidateChunk.length > MAX_ITEMS_PER_CHUNK_DOC ||
        !fitsWithinByteLimit({ snapshots: candidateChunk }, SNAPSHOT_OVERFLOW_CHUNK_MAX_BYTES))
    ) {
      overflowChunks.push(currentChunk);
      currentChunk = [safeSnap];
    } else {
      currentChunk = candidateChunk;
    }
  }
  if (currentChunk.length > 0) {
    overflowChunks.push(currentChunk);
  }

  const overflowSig = olderSnapshots
    .map(
      (s) =>
        `${s.id}:${s.extractedDate}:${s.extractedAtIso}:${s.recordsP?.length || s.recordsJ?.length || s.records.length}`
    )
    .join('|')
    .slice(0, 300);

  return {
    mainBundle: {
      ...bundle,
      snapshots: mainSnapshots,
      overflowChunkCount: overflowChunks.length,
      overflowSig,
    },
    overflowChunks,
  };
}

async function preparePickingRecordsChunkOps(
  docId: string,
  snapId: string,
  recordsSig: string,
  records: CloudCompactRecord[]
): Promise<{
  meta?: GeneralStockCloudDetailMeta;
  ops: BatchWriteOp[];
  manifestEntry?: GeneralStockCloudDetailMeta;
}> {
  if (records.length === 0) {
    return { meta: undefined, ops: [] };
  }

  const manifest =
    readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(PICKING_RECORDS_MANIFEST_KEY) || {};
  const existing = manifest[snapId];
  if (existing && existing.sig === recordsSig && existing.chunkCount > 0) {
    pickingRecordsChunkSessionCache.set(`${snapId}::${recordsSig}`, records);
    return { meta: existing, ops: [] };
  }

  // Group records strictly in blocks of up to MAX_ITEMS_PER_CHUNK_DOC (500) items per document,
  // compressed with gzip and safely < 1 MB per Firestore doc, committed via writeBatch.
  const ops: BatchWriteOp[] = [];
  let compressedFlag = false;
  let chunkIdx = 0;

  for (let start = 0; start < records.length; start += MAX_ITEMS_PER_CHUNK_DOC) {
    const slice = records.slice(start, start + MAX_ITEMS_PER_CHUNK_DOC);
    const jsonStr = JSON.stringify(slice);
    const { b64, compressed } = await compressUtf8ToBase64(jsonStr);
    compressedFlag = compressed;

    // Safety guard: if an exceptionally dense 500-item block exceeds DETAIL_CHUNK_MAX_CHARS, split in sub-slices
    if (b64.length <= DETAIL_CHUNK_MAX_CHARS) {
      ops.push({
        ref: doc(db, 'panels', docId, 'snapshot_chunks', `${snapId}__c${chunkIdx}`),
        data: {
          i: chunkIdx,
          sig: recordsSig,
          compressed,
          count: slice.length,
          data: b64,
        },
      });
      chunkIdx += 1;
    } else {
      const half = Math.max(50, Math.floor(slice.length / 2));
      for (let sub = 0; sub < slice.length; sub += half) {
        const subSlice = slice.slice(sub, sub + half);
        const subEncoded = await compressUtf8ToBase64(JSON.stringify(subSlice));
        compressedFlag = subEncoded.compressed;
        ops.push({
          ref: doc(db, 'panels', docId, 'snapshot_chunks', `${snapId}__c${chunkIdx}`),
          data: {
            i: chunkIdx,
            sig: recordsSig,
            compressed: subEncoded.compressed,
            count: subSlice.length,
            data: subEncoded.b64,
          },
        });
        chunkIdx += 1;
      }
    }
  }

  if (chunkIdx <= 0 || chunkIdx > 24) {
    return { meta: undefined, ops: [] };
  }

  const meta: GeneralStockCloudDetailMeta = {
    docPrefix: snapId,
    chunkCount: chunkIdx,
    compressed: compressedFlag,
    sig: recordsSig,
  };
  return { meta, ops, manifestEntry: meta };
}

async function loadCloudPickingRecordsChunks(
  docId: string,
  meta: GeneralStockCloudDetailMeta,
  forceServer = false
): Promise<CloudCompactRecord[] | null> {
  if (!meta || !meta.docPrefix || !meta.chunkCount || meta.chunkCount <= 0) {
    return null;
  }
  const cacheKey = `${meta.docPrefix}::${meta.sig}`;
  if (!forceServer && pickingRecordsChunkSessionCache.has(cacheKey)) {
    return pickingRecordsChunkSessionCache.get(cacheKey) || null;
  }
  if (isFirestoreQuotaExceeded()) return null;

  const readChunk = async (idx: number, serverOnly: boolean) => {
    const chunkRef = doc(db, 'panels', docId, 'snapshot_chunks', `${meta.docPrefix}__c${idx}`);
    return readSingleDocQuietly(chunkRef, serverOnly);
  };

  let snaps = await Promise.all(
    Array.from({ length: meta.chunkCount }, (_, idx) => readChunk(idx, forceServer))
  );

  const staleIndices: number[] = [];
  for (let idx = 0; idx < snaps.length; idx++) {
    const snap = snaps[idx];
    if (!snap || !snap.exists()) {
      staleIndices.push(idx);
      continue;
    }
    const d = snap.data() as { data?: string; sig?: string };
    if (!d || typeof d.data !== 'string' || d.data === '-' || (meta.sig && d.sig && d.sig !== meta.sig)) {
      staleIndices.push(idx);
    }
  }
  if (staleIndices.length > 0 && !forceServer && !isFirestoreQuotaExceeded()) {
    const freshSnaps = await Promise.all(staleIndices.map((idx) => readChunk(idx, true)));
    snaps = [...snaps];
    staleIndices.forEach((chunkIdx, i) => {
      if (freshSnaps[i]) {
        snaps[chunkIdx] = freshSnaps[i];
      }
    });
  }

  const allRecords: CloudCompactRecord[] = [];
  for (const snap of snaps) {
    if (!snap || !snap.exists()) return null;
    const d = snap.data() as { data?: string; sig?: string; compressed?: boolean };
    if (!d || typeof d.data !== 'string' || d.data === '-') return null;
    if (meta.sig && d.sig && d.sig !== meta.sig) return null;
    try {
      const jsonStr = await decompressBase64ToUtf8(
        d.data,
        d.compressed !== undefined ? Boolean(d.compressed) : Boolean(meta.compressed)
      );
      const parsed = JSON.parse(jsonStr);
      if (Array.isArray(parsed)) {
        allRecords.push(...(parsed as CloudCompactRecord[]));
      }
    } catch (err) {
      console.warn('Falha ao descomprimir bloco de registros do Picking:', err);
      return null;
    }
  }

  pickingRecordsChunkSessionCache.set(cacheKey, allRecords);
  return allRecords;
}

const EXPEDICAO_INLINE_MAX_CHARS = 120_000;
const EXPEDICAO_DETAIL_MANIFEST_KEY = 'transitolog_exp_detail_manifest_v1';
const expedicaoDetailSessionCache = new Map<
  string,
  { packedRows: string; pltMetaPacked?: string }
>();
let attemptedLegacyPickingRecovery = false;

async function prepareExpedicaoDetailChunkOps(
  docId: string,
  snapId: string,
  detailSig: string,
  packedRows: string,
  pltMetaPacked?: string,
  existingMeta?: GeneralStockCloudDetailMeta
): Promise<{
  meta?: GeneralStockCloudDetailMeta;
  ops: BatchWriteOp[];
  manifestEntry?: GeneralStockCloudDetailMeta;
}> {
  if (isFirestoreQuotaExceeded()) return { meta: existingMeta, ops: [] };

  if (existingMeta && existingMeta.sig === detailSig && existingMeta.chunkCount > 0) {
    expedicaoDetailSessionCache.set(`${snapId}::${detailSig}`, {
      packedRows,
      ...(pltMetaPacked !== undefined ? { pltMetaPacked } : {}),
    });
    return { meta: existingMeta, ops: [] };
  }

  const manifest =
    readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(EXPEDICAO_DETAIL_MANIFEST_KEY) || {};
  const existing = manifest[snapId];
  if (existing && existing.sig === detailSig && existing.chunkCount > 0) {
    expedicaoDetailSessionCache.set(`${snapId}::${detailSig}`, {
      packedRows,
      ...(pltMetaPacked !== undefined ? { pltMetaPacked } : {}),
    });
    return { meta: existing, ops: [] };
  }

  const payloadJson = JSON.stringify({
    v: 1,
    packedRows,
    ...(pltMetaPacked !== undefined ? { pltMetaPacked } : {}),
  });
  const { b64, compressed } = await compressUtf8ToBase64(payloadJson);

  const chunkCount = Math.ceil(b64.length / DETAIL_CHUNK_MAX_CHARS);
  if (chunkCount <= 0 || chunkCount > DETAIL_MAX_CHUNKS_PER_REPORT) {
    return { meta: existingMeta, ops: [] };
  }

  const ops: BatchWriteOp[] = [];
  for (let i = 0; i < chunkCount; i++) {
    const chunkData = b64.slice(i * DETAIL_CHUNK_MAX_CHARS, (i + 1) * DETAIL_CHUNK_MAX_CHARS);
    ops.push({
      ref: doc(db, 'panels', docId, 'expedicao_details', `${snapId}__c${i}`),
      data: {
        i,
        total: chunkCount,
        sig: detailSig,
        compressed,
        data: chunkData,
      },
    });
  }

  const meta: GeneralStockCloudDetailMeta = {
    docPrefix: snapId,
    chunkCount,
    compressed,
    sig: detailSig,
  };
  return { meta, ops, manifestEntry: meta };
}

async function loadCloudExpedicaoDetail(
  docId: string,
  meta: GeneralStockCloudDetailMeta,
  forceServer = false
): Promise<{ packedRows: string; pltMetaPacked?: string } | null> {
  if (!meta || !meta.docPrefix || !meta.chunkCount || meta.chunkCount <= 0) {
    return null;
  }
  const cacheKey = `${meta.docPrefix}::${meta.sig}`;
  if (!forceServer && expedicaoDetailSessionCache.has(cacheKey)) {
    return expedicaoDetailSessionCache.get(cacheKey) || null;
  }
  if (isFirestoreQuotaExceeded()) return null;

  const readChunk = async (idx: number, serverOnly: boolean) => {
    const chunkRef = doc(db, 'panels', docId, 'expedicao_details', `${meta.docPrefix}__c${idx}`);
    return readSingleDocQuietly(chunkRef, serverOnly);
  };

  let snaps = await Promise.all(
    Array.from({ length: meta.chunkCount }, (_, idx) => readChunk(idx, forceServer))
  );

  const staleIndices: number[] = [];
  for (let idx = 0; idx < snaps.length; idx++) {
    const snap = snaps[idx];
    if (!snap || !snap.exists()) {
      staleIndices.push(idx);
      continue;
    }
    const d = snap.data() as { data?: string; sig?: string };
    if (!d || typeof d.data !== 'string' || d.data === '-' || (meta.sig && d.sig && d.sig !== meta.sig)) {
      staleIndices.push(idx);
    }
  }
  if (staleIndices.length > 0 && !forceServer && !isFirestoreQuotaExceeded()) {
    const freshSnaps = await Promise.all(staleIndices.map((idx) => readChunk(idx, true)));
    snaps = [...snaps];
    staleIndices.forEach((chunkIdx, i) => {
      if (freshSnaps[i]) {
        snaps[chunkIdx] = freshSnaps[i];
      }
    });
  }

  const parts: string[] = [];
  for (const snap of snaps) {
    if (!snap || !snap.exists()) return null;
    const d = snap.data() as { data?: string; sig?: string };
    if (!d || typeof d.data !== 'string' || d.data === '-') return null;
    if (meta.sig && d.sig && d.sig !== meta.sig) return null;
    parts.push(d.data);
  }

  try {
    const jsonStr = await decompressBase64ToUtf8(parts.join(''), Boolean(meta.compressed));
    const parsed = JSON.parse(jsonStr) as {
      packedRows?: string;
      pltMetaPacked?: string;
    };
    if (!parsed || typeof parsed.packedRows !== 'string') return null;
    const result = {
      packedRows: parsed.packedRows,
      ...(typeof parsed.pltMetaPacked === 'string' && parsed.pltMetaPacked.length > 0
        ? { pltMetaPacked: parsed.pltMetaPacked }
        : {}),
    };
    expedicaoDetailSessionCache.set(cacheKey, result);
    return result;
  } catch (err) {
    console.warn('Falha ao descomprimir detalhamento da Expedição:', err);
    return null;
  }
}

async function hydrateExpedicaoDetailsOnResult(
  docId: string,
  result: CloudPanelLoadResult,
  forceServer = false
): Promise<CloudPanelLoadResult> {
  if (!result.snapshots.length) return result;
  const needsHydration = result.snapshots.some(
    (s) =>
      s.expedicaoData?.detailMeta &&
      s.expedicaoData.detailMeta.chunkCount > 0 &&
      (!s.expedicaoData.packedRows || s.expedicaoData.packedRows.length === 0)
  );
  if (!needsHydration) return result;

  const hydratedSnapshots = await Promise.all(
    result.snapshots.map(async (snap) => {
      const exp = snap.expedicaoData;
      if (
        !exp ||
        !exp.detailMeta ||
        exp.detailMeta.chunkCount <= 0 ||
        (exp.packedRows && exp.packedRows.length > 0)
      ) {
        return snap;
      }
      const detail = await loadCloudExpedicaoDetail(docId, exp.detailMeta, forceServer);
      if (!detail) return snap;
      return {
        ...snap,
        expedicaoData: {
          ...exp,
          packedRows: detail.packedRows,
          ...(detail.pltMetaPacked !== undefined ? { pltMetaPacked: detail.pltMetaPacked } : {}),
        },
      };
    })
  );

  return {
    ...result,
    snapshots: hydratedSnapshots,
  };
}

async function recoverLegacyPickingSnapshotsFromCloud(
  existing: CloudPanelLoadResult
): Promise<CloudPanelLoadResult> {
  if (
    attemptedLegacyPickingRecovery ||
    isFirestoreQuotaExceeded() ||
    existing.snapshots.length > 3
  ) {
    return existing;
  }
  attemptedLegacyPickingRecovery = true;

  const deletedSet = new Set(existing.deletedIds || []);
  const recovered: SavedSnapshot[] = [];

  const readSubcollection = async (panelName: string) => {
    try {
      const q = query(collection(db, 'panels', panelName, 'snapshots'), limit(50));
      const snap = await getDocs(q);
      snap.forEach((docSnap) => {
        const raw = docSnap.data() as CloudSnapshotDoc;
        if (
          !raw ||
          typeof raw !== 'object' ||
          !raw.fileName ||
          resolveCloudSnapshotRecords(raw).length === 0
        ) {
          return;
        }
        const safeId = sanitizeFirestoreId(raw.id || docSnap.id);
        if (safeId.includes('-demo-') || deletedSet.has(safeId)) return;
        const panelLower = String(raw.panelId || panelName).toLowerCase();
        if (
          panelLower.includes('recebimento') ||
          panelLower.includes('expedicao') ||
          panelLower.includes('sorter')
        ) {
          return;
        }
        recovered.push(rehydrateCloudSnapshot({ ...raw, id: raw.id || docSnap.id }));
      });
    } catch (err) {
      if (isQuotaExceededError(err)) {
        markFirestoreQuotaExceeded();
      }
    }
  };

  await Promise.all([readSubcollection('principal'), readSubcollection('picking')]);

  if (recovered.length === 0) {
    return existing;
  }

  const merged = sortSnapshotsChronologically(
    deduplicateSnapshotsByReportDate([...recovered, ...existing.snapshots])
  );
  if (merged.length <= existing.snapshots.length) {
    return existing;
  }

  return {
    ...existing,
    exists: true,
    isPublished: true,
    snapshots: merged,
    recoveredFromLegacy: true,
  };
}

export async function hydrateSnapshotsBundleWithOverflow(
  docId: string,
  bundle: CloudTabSnapshotsBundleDoc | null,
  forceServer = false
): Promise<CloudPanelLoadResult> {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return hydrateSnapshotsBundle(bundle);
  }
  const chunkCount = Number(bundle.overflowChunkCount) || 0;
  let overflowSnapshots: CloudSnapshotDoc[] | undefined = undefined;

  if (chunkCount > 0) {
    const sig = String(bundle.overflowSig || '');
    const cacheKey = `${docId}::${chunkCount}::${sig}`;
    if (!forceServer && snapshotOverflowSessionCache.has(cacheKey)) {
      overflowSnapshots = snapshotOverflowSessionCache.get(cacheKey);
    } else {
      const snaps = await Promise.all(
        Array.from({ length: chunkCount }, (_, idx) =>
          readSingleDocQuietly(doc(db, 'panels', docId, 'snapshot_overflow', `c${idx}`), forceServer)
        )
      );
      const loaded: CloudSnapshotDoc[] = [];
      for (const snap of snaps) {
        if (snap && snap.exists()) {
          const data = snap.data() as { snapshots?: CloudSnapshotDoc[] };
          if (Array.isArray(data?.snapshots)) {
            loaded.push(...data.snapshots);
          }
        }
      }
      snapshotOverflowSessionCache.set(cacheKey, loaded);
      overflowSnapshots = loaded;
    }
  }

  // Hydrate any chunked Picking records (<=500 items/doc in snapshot_chunks) on demand
  const hydrateRecordsChunkMeta = async (items: CloudSnapshotDoc[]): Promise<CloudSnapshotDoc[]> => {
    const needsChunks = items.some(
      (s) =>
        s.recordsChunkMeta &&
        s.recordsChunkMeta.chunkCount > 0 &&
        (!s.records || s.records.length === 0) &&
        !s.recordsJ
    );
    if (!needsChunks) return items;
    return Promise.all(
      items.map(async (s) => {
        if (
          !s.recordsChunkMeta ||
          s.recordsChunkMeta.chunkCount <= 0 ||
          (s.records && s.records.length > 0) ||
          s.recordsJ
        ) {
          return s;
        }
        const loadedRecords = await loadCloudPickingRecordsChunks(
          docId,
          s.recordsChunkMeta,
          forceServer
        );
        if (!loadedRecords || loadedRecords.length === 0) return s;
        return { ...s, records: loadedRecords };
      })
    );
  };

  const hydratedMainSnaps = await hydrateRecordsChunkMeta(bundle.snapshots);
  const hydratedOverflowSnaps = overflowSnapshots
    ? await hydrateRecordsChunkMeta(overflowSnapshots)
    : undefined;

  const baseResult = hydrateSnapshotsBundle(
    { ...bundle, snapshots: hydratedMainSnaps },
    hydratedOverflowSnaps
  );
  return hydrateExpedicaoDetailsOnResult(docId, baseResult, forceServer);
}

export function readCachedCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID
): CloudPanelLoadResult | null {
  const { docId } = getTabDocIdForSnapshots(panelId);
  const cached = readLocalJson<CloudTabSnapshotsBundleDoc>(`${LOCAL_CACHE_PREFIX}${docId}`);
  if (!cached) return null;
  return hydrateSnapshotsBundle(cached);
}

export async function loadCloudPanelSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudPanelLoadResult> {
  const { docId } = getTabDocIdForSnapshots(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudPanelLoadResult;
  }

  const ref = doc(db, 'panels', docId);
  const snap = await readSingleDocQuietly(ref, forceServer);

  if (snap && snap.exists()) {
    const raw = snap.data() as CloudTabSnapshotsBundleDoc;
    writeLocalJson(cacheKey, raw);
    let hydrated = await hydrateSnapshotsBundleWithOverflow(docId, raw, forceServer);
    if (docId === PICKING_DOC_ID && hydrated.snapshots.length <= 3) {
      hydrated = await recoverLegacyPickingSnapshotsFromCloud(hydrated);
    }
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const localCached = readLocalJson<CloudTabSnapshotsBundleDoc>(cacheKey);
  if (localCached) {
    let hydrated = await hydrateSnapshotsBundleWithOverflow(docId, localCached, forceServer);
    if (docId === PICKING_DOC_ID && hydrated.snapshots.length <= 3) {
      hydrated = await recoverLegacyPickingSnapshotsFromCloud(hydrated);
    }
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  let empty: CloudPanelLoadResult = {
    exists: false,
    isPublished: false,
    ownerUid: null,
    baselineSnapshotId: '',
    latestSnapshotId: '',
    snapshots: [],
  };
  if (docId === PICKING_DOC_ID) {
    empty = await recoverLegacyPickingSnapshotsFromCloud(empty);
  }
  sessionReadCache.set(docId, empty);
  return empty;
}

export async function publishSnapshotsToCloud(
  panelId: string,
  snapshots: SavedSnapshot[],
  ownerUid: string,
  baselineSnapshotId: string,
  latestSnapshotId: string,
  deletedIds?: string[]
): Promise<PublishSnapshotsResult> {
  const { docId, tab } = getTabDocIdForSnapshots(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const orderedSnapshots = deduplicateSnapshotsByReportDate(snapshots);
  const effectiveBaselineId = sanitizeFirestoreId(
    baselineSnapshotId || orderedSnapshots[0]?.id || ''
  );
  const effectiveLatestId = sanitizeFirestoreId(
    latestSnapshotId || orderedSnapshots[orderedSnapshots.length - 1]?.id || ''
  );

  const publishedDatesMap = new Map<string, string>();
  const publishedHashesMap = new Map<string, string>();
  const orderedDateLabels: string[] = [];
  const compactItems: CloudSnapshotDoc[] = [];
  const detailOps: BatchWriteOp[] = [];
  const pendingPickingManifestUpdates: Array<{
    snapId: string;
    meta: GeneralStockCloudDetailMeta;
    records: CloudCompactRecord[];
  }> = [];
  const pendingExpManifestUpdates: Array<{
    snapId: string;
    meta: GeneralStockCloudDetailMeta;
    packedRows: string;
    pltMetaPacked?: string;
  }> = [];

  for (let i = 0; i < orderedSnapshots.length; i++) {
    const snap = orderedSnapshots[i]!;
    const snapId = sanitizeFirestoreId(snap.id);
    const snapHash = computePickingSnapshotHash(snap);
    const reportDate = nonEmptyTrimmed(
      getSnapshotReportDateKey(snap) || snap.extractedDate,
      getTodayIsoDate(),
      20
    );
    const cutoffDate = getSnapshotCutoffDateKey(snap);
    publishedDatesMap.set(snapId, reportDate);
    publishedHashesMap.set(snapId, snapHash);
    orderedDateLabels.push(formatIsoDatePtBr(cutoffDate).slice(0, 5) || snap.label);
    const isLatest = i === orderedSnapshots.length - 1;
    const compactDoc = compactSnapshotForCloud(snap, safePanelId, safeOwnerUid, isLatest);

    if (tab === 'expedicao' && compactDoc.expedicaoData) {
      if (!isLatest) {
        // Historical dates: save ONLY consolidated KPIs/summaries in Firestore (no old row-level details)
        compactDoc.expedicaoData = {
          ...compactDoc.expedicaoData,
          packedRows: '',
          pltMetaPacked: undefined,
          detailMeta: undefined,
        };
      } else {
        const rawPacked = compactDoc.expedicaoData.packedRows || '';
        const rawMeta = compactDoc.expedicaoData.pltMetaPacked;
        const totalChars = rawPacked.length + (rawMeta?.length || 0);
        if (totalChars > EXPEDICAO_INLINE_MAX_CHARS) {
          const detailSig = `exp_v2::${compactDoc.id}::${compactDoc.extractedDate}::${compactDoc.extractedAtIso}::r${rawPacked.length}::m${rawMeta?.length || 0}`;
          const prepared = await prepareExpedicaoDetailChunkOps(
            docId,
            compactDoc.id,
            detailSig,
            rawPacked,
            rawMeta,
            snap.expedicaoData?.detailMeta
          );
          if (prepared.meta) {
            compactDoc.expedicaoData = {
              ...compactDoc.expedicaoData,
              packedRows: '',
              pltMetaPacked: undefined,
              detailMeta: prepared.meta,
            };
            if (prepared.ops.length > 0) {
              detailOps.push(...prepared.ops);
            }
            if (prepared.manifestEntry) {
              pendingExpManifestUpdates.push({
                snapId: compactDoc.id,
                meta: prepared.manifestEntry,
                packedRows: rawPacked,
                pltMetaPacked: rawMeta,
              });
            }
          }
        }
      }
    } else if (tab === 'recebimento') {
      // Pack Recebimento into compact KPI TSV (zero nested map-array index write amplification)
      const kpiTsv = packRecordsKpiTsv(compactDoc.records);
      compactDoc.records = [];
      compactDoc.recordsP = kpiTsv;
      compactDoc.recordsJ = undefined;
      compactDoc.recordsChunkMeta = undefined;
    } else {
      // PICKING:
      // - Historical dates (!isLatest): store ONLY consolidated KPIs in compact TSV (recordsP, records: [])
      // - Latest date (isLatest): pack full PLT/ILPN/user detail into recordsJ (<=500 items & <=180KB)
      //   OR chunked <=500 items/doc in snapshot_chunks via writeBatch (zero nested map-array index entries!)
      const rawRecords = compactDoc.records;
      const kpiTsv = packRecordsKpiTsv(rawRecords);
      if (!isLatest) {
        compactDoc.records = [];
        compactDoc.recordsP = kpiTsv;
        compactDoc.recordsJ = undefined;
        compactDoc.recordsChunkMeta = undefined;
      } else {
        const jsonStr = rawRecords.length > 0 ? JSON.stringify(rawRecords) : '';
        if (
          rawRecords.length <= MAX_ITEMS_PER_CHUNK_DOC &&
          getUtf8ByteLength(jsonStr) <= PICKING_RECORDS_INLINE_MAX_BYTES
        ) {
          compactDoc.records = [];
          compactDoc.recordsJ = jsonStr || undefined;
          compactDoc.recordsP = jsonStr ? undefined : kpiTsv;
          compactDoc.recordsChunkMeta = undefined;
        } else {
          const recordsSig = `pic_v1::${compactDoc.id}::${compactDoc.extractedDate}::${compactDoc.extractedAtIso}::n${rawRecords.length}::b${jsonStr.length}`;
          const prepared = await preparePickingRecordsChunkOps(
            docId,
            compactDoc.id,
            recordsSig,
            rawRecords
          );
          if (prepared.meta) {
            compactDoc.records = [];
            compactDoc.recordsP = kpiTsv;
            compactDoc.recordsJ = undefined;
            compactDoc.recordsChunkMeta = prepared.meta;
            if (prepared.ops.length > 0) {
              detailOps.push(...prepared.ops);
            }
            if (prepared.manifestEntry) {
              pendingPickingManifestUpdates.push({
                snapId: compactDoc.id,
                meta: prepared.manifestEntry,
                records: rawRecords,
              });
            }
          } else {
            compactDoc.records = [];
            compactDoc.recordsP = kpiTsv;
            compactDoc.recordsJ = undefined;
            compactDoc.recordsChunkMeta = undefined;
          }
        }
      }
    }

    compactItems.push(compactDoc);
  }

  const activeIds = new Set(compactItems.map((c) => sanitizeFirestoreId(c.id)));
  const cleanDeletedIds = Array.isArray(deletedIds)
    ? Array.from(
        new Set(deletedIds.map((d) => sanitizeFirestoreId(d)).filter((d) => d && !activeIds.has(d)))
      ).slice(-100)
    : [];

  const publishPayloadSig = [
    SNAPSHOT_BUNDLE_FORMAT_VERSION,
    effectiveBaselineId,
    effectiveLatestId,
    Array.from(publishedHashesMap.values()).join('|'),
    cleanDeletedIds.join(','),
  ].join('::');

  if (lastPublishedTabPayloadSig.get(docId) === publishPayloadSig && detailOps.length === 0) {
    return { publishedDatesMap, publishedHashesMap, orderedDateLabels };
  }

  const rawBundle: CloudTabSnapshotsBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab,
    ownerUid: safeOwnerUid,
    isPublished: true,
    formatVersion: SNAPSHOT_BUNDLE_FORMAT_VERSION,
    baselineSnapshotId: effectiveBaselineId,
    latestSnapshotId: effectiveLatestId,
    snapshots: compactItems,
    ...(cleanDeletedIds.length > 0 ? { deletedIds: cleanDeletedIds } : {}),
  };

  let { mainBundle, overflowChunks } = splitSnapshotsBundleWithOverflow(rawBundle, MAX_DOC_BYTES);

  const buildTabCommitOps = (
    targetMain: CloudTabSnapshotsBundleDoc,
    targetOverflow: CloudSnapshotDoc[][]
  ): BatchWriteOp[] => {
    const ops: BatchWriteOp[] = [...detailOps];
    const nextOverflowSig = targetMain.overflowSig || '';
    const prevOverflowSig = getLastWrittenOverflowSig(docId);
    if (targetOverflow.length > 0 && (!nextOverflowSig || nextOverflowSig !== prevOverflowSig)) {
      targetOverflow.forEach((chunkSnapshots, chunkIdx) => {
        ops.push({
          ref: doc(db, 'panels', docId, 'snapshot_overflow', `c${chunkIdx}`),
          data: {
            i: chunkIdx,
            total: targetOverflow.length,
            snapshots: chunkSnapshots,
          },
        });
      });
    }
    ops.push({
      ref: doc(db, 'panels', docId),
      data: targetMain as unknown as Record<string, unknown>,
    });
    ops.push(buildSyncMetadataOp(tab, publishPayloadSig));
    return ops;
  };

  let writeRes = await commitBatchWrites(buildTabCommitOps(mainBundle, overflowChunks));
  if (!writeRes.ok && writeRes.isSizeOrInvalidArg) {
    const fallback = splitSnapshotsBundleWithOverflow(rawBundle, FALLBACK_MAX_DOC_BYTES);
    mainBundle = fallback.mainBundle;
    overflowChunks = fallback.overflowChunks;
    writeRes = await commitBatchWrites(buildTabCommitOps(mainBundle, overflowChunks));
  }
  if (!writeRes.ok) {
    throw (
      writeRes.error ||
      new Error(
        writeRes.quotaExceeded
          ? 'resource-exhausted'
          : `Falha ao publicar aba ${docId} na nuvem.`
      )
    );
  }

  if (pendingPickingManifestUpdates.length > 0) {
    const manifest =
      readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(PICKING_RECORDS_MANIFEST_KEY) || {};
    for (const u of pendingPickingManifestUpdates) {
      manifest[u.snapId] = u.meta;
      pickingRecordsChunkSessionCache.set(`${u.snapId}::${u.meta.sig}`, u.records);
    }
    writeLocalJson(PICKING_RECORDS_MANIFEST_KEY, manifest);
  }
  if (pendingExpManifestUpdates.length > 0) {
    const manifest =
      readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(EXPEDICAO_DETAIL_MANIFEST_KEY) || {};
    for (const u of pendingExpManifestUpdates) {
      manifest[u.snapId] = u.meta;
      expedicaoDetailSessionCache.set(`${u.snapId}::${u.meta.sig}`, {
        packedRows: u.packedRows,
        ...(u.pltMetaPacked !== undefined ? { pltMetaPacked: u.pltMetaPacked } : {}),
      });
    }
    writeLocalJson(EXPEDICAO_DETAIL_MANIFEST_KEY, manifest);
  }

  setLastWrittenOverflowSig(docId, mainBundle.overflowSig || '');
  lastPublishedTabPayloadSig.set(docId, publishPayloadSig);

  const allOverflow = overflowChunks.flat();
  if (overflowChunks.length > 0 && mainBundle.overflowSig) {
    snapshotOverflowSessionCache.set(
      `${docId}::${overflowChunks.length}::${mainBundle.overflowSig}`,
      allOverflow
    );
  }
  writeLocalJson(cacheKey, mainBundle);
  const hydratedAfterPublish = await hydrateSnapshotsBundleWithOverflow(docId, mainBundle, false);
  sessionReadCache.set(docId, hydratedAfterPublish);

  return { publishedDatesMap, publishedHashesMap, orderedDateLabels };
}

export async function clearCloudPanelSnapshots(panelId: string): Promise<void> {
  const { docId, tab } = getTabDocIdForSnapshots(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  lastWrittenOverflowSigCache.delete(docId);
  lastPublishedTabPayloadSig.delete(docId);
  const clearedAtIso = new Date().toISOString();
  const emptyBundle: CloudTabSnapshotsBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab,
    ownerUid: 'panel_admin',
    isPublished: true,
    formatVersion: SNAPSHOT_BUNDLE_FORMAT_VERSION,
    baselineSnapshotId: '',
    latestSnapshotId: '',
    snapshots: [],
    overflowChunkCount: 0,
    overflowSig: '',
    clearedAtIso,
  };
  sessionReadCache.set(docId, hydrateSnapshotsBundle(emptyBundle));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(
    ref,
    emptyBundle as unknown as Record<string, unknown>,
    tab,
    `clear_${clearedAtIso}`
  );
}

// ============================================================================
// SORTER (1 único documento para a aba Sorter)
// ============================================================================

export function computeSorterSnapshotHash(s: SorterSavedSnapshot): string {
  const sheetName =
    s.workbook.sheets[s.selectedSheetIndex]?.name ||
    s.workbook.sheets[0]?.name ||
    '';
  const cloudBuckets = s.cloudBuckets || [];
  const hasCde =
    !s.isCloudCompact ||
    cloudBuckets.length === 0 ||
    cloudBuckets.some(
      (b) => b.st !== undefined || b.es !== undefined || b.v !== undefined
    );
  return [
    sanitizeFirestoreId(s.id),
    getSorterReportDateKey(s),
    sheetName,
    s.workbook.fileName,
    s.workbook.fileSize,
    s.extractedAtIso || '',
    s.criteria.colFLetter,
    s.criteria.colGLetter,
    s.criteria.colHLetter,
    s.criteria.dateColLetter,
    s.criteria.hasHeaderRow ? '1' : '0',
    s.criteria.referenceMode,
    hasCde ? 'cde1' : 'cde0',
  ].join(':');
}

function consolidateSorterBucketsForHistory(
  buckets: SorterCloudBucket[]
): SorterCloudBucket[] {
  const map = new Map<string, SorterCloudBucket>();
  for (const b of buckets) {
    const k = `${b.s}__${b.d}`;
    const ex = map.get(k);
    if (ex) {
      ex.f += Number.isFinite(b.f) ? b.f : 0;
      ex.g += Number.isFinite(b.g) ? b.g : 0;
      ex.n += Number.isFinite(b.n) ? b.n : 0;
      if (b.h) ex.h = true;
      if (b.c) ex.c = true;
      if (b.v !== undefined && Number.isFinite(b.v)) {
        ex.v = (ex.v || 0) + b.v;
      }
    } else {
      map.set(k, {
        s: b.s,
        d: b.d,
        l: b.l,
        t: Number.isFinite(b.t) ? b.t : 0,
        h: Boolean(b.h),
        c: Boolean(b.c),
        f: Number.isFinite(b.f) ? b.f : 0,
        g: Number.isFinite(b.g) ? b.g : 0,
        n: Number.isFinite(b.n) ? b.n : 0,
        ...(b.v !== undefined && Number.isFinite(b.v) ? { v: b.v } : {}),
      });
    }
  }
  return Array.from(map.values());
}

function packSorterBucketsTsv(buckets: SorterCloudBucket[]): string {
  const lines: string[] = [];
  for (const b of buckets) {
    const s = sanitizePackedToken(b.s || '', 64);
    const d = sanitizePackedToken(b.d || 'SEM_DATA', 32) || 'SEM_DATA';
    const l = sanitizePackedToken(b.l || d, 32) || d;
    const t = Number.isFinite(b.t) ? String(b.t) : '0';
    const h = b.h ? '1' : '0';
    const c = b.c ? '1' : '0';
    const f = Math.round((Number.isFinite(b.f) ? b.f : 0) * 10000) / 10000;
    const g = Math.round((Number.isFinite(b.g) ? b.g : 0) * 10000) / 10000;
    const n = Math.round(Number.isFinite(b.n) ? b.n : 0);
    const st = b.st ? sanitizePackedToken(b.st, 48) : '';
    const es = b.es ? sanitizePackedToken(b.es, 48) : '';
    const u =
      b.u !== undefined && Number.isFinite(b.u)
        ? String(Math.round(b.u * 10000) / 10000)
        : '';
    const v =
      b.v !== undefined && Number.isFinite(b.v)
        ? String(Math.round(b.v * 10000) / 10000)
        : '';
    lines.push(`${s}\t${d}\t${l}\t${t}\t${h}\t${c}\t${f}\t${g}\t${n}\t${st}\t${es}\t${u}\t${v}`);
  }
  return lines.join('\n');
}

function unpackSorterBucketsTsv(
  packed?: string,
  legacy?: SorterCloudBucket[]
): SorterCloudBucket[] {
  if (typeof packed === 'string' && packed.trim() !== '' && packed.trim() !== '-') {
    const out: SorterCloudBucket[] = [];
    for (const line of packed.split('\n')) {
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 9) continue;
      const s = (parts[0] || '').trim();
      const d = (parts[1] || 'SEM_DATA').trim();
      const l = (parts[2] || d).trim();
      const tRaw = (parts[3] || '').trim();
      const t = tRaw !== '' && Number.isFinite(Number(tRaw)) ? Number(tRaw) : 0;
      const h = parts[4] === '1';
      const c = parts[5] === '1';
      const f = Number(parts[6]) || 0;
      const g = Number(parts[7]) || 0;
      const n = Number(parts[8]) || 0;
      const st = (parts[9] || '').trim();
      const es = (parts[10] || '').trim();
      const uRaw = (parts[11] || '').trim();
      const vRaw = (parts[12] || '').trim();
      const bucket: SorterCloudBucket = { s, d, l, t, h, c, f, g, n };
      if (st) bucket.st = st;
      if (es) bucket.es = es;
      if (uRaw !== '' && Number.isFinite(Number(uRaw))) {
        bucket.u = Number(uRaw);
      }
      if (vRaw !== '' && Number.isFinite(Number(vRaw))) {
        bucket.v = Number(vRaw);
      }
      out.push(bucket);
    }
    return out;
  }
  return Array.isArray(legacy) ? legacy : [];
}

export function compactSorterSnapshotForCloud(
  snapshot: SorterSavedSnapshot,
  panelId: string,
  ownerUid: string,
  isLatest: boolean = true
): CloudSorterSnapshotDoc {
  const sheet =
    snapshot.workbook.sheets[snapshot.selectedSheetIndex] ||
    snapshot.workbook.sheets[0];

  const { buckets, headers, maxFileTimestampMs } = buildSorterCloudPayloadData(snapshot);
  const finalBuckets = isLatest ? buckets : consolidateSorterBucketsForHistory(buckets);
  const rawFileSize = Number(snapshot.workbook.fileSize);

  // Salva apenas o resumo compactado em TSV (zero arrays de mapas no Firestore / zero linhas brutas)
  return {
    id: sanitizeFirestoreId(snapshot.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    isPublished: true,
    label: nonEmptyTrimmed(snapshot.label || snapshot.workbook.fileName, 'Sorter', 200),
    fileName: nonEmptyTrimmed(snapshot.workbook.fileName, 'sorter.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(snapshot.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    hasDetectedHeader: Boolean(snapshot.criteria.hasHeaderRow),
    extractedDate: nonEmptyTrimmed(getSorterReportDateKey(snapshot), getTodayIsoDate(), 20),
    extractedAtIso: nonEmptyTrimmed(snapshot.extractedAtIso, new Date().toISOString(), 50),
    colFLetter: nonEmptyTrimmed(snapshot.criteria.colFLetter, 'F', 10),
    colGLetter: nonEmptyTrimmed(snapshot.criteria.colGLetter, 'G', 10),
    colHLetter: nonEmptyTrimmed(snapshot.criteria.colHLetter, 'H', 10),
    dateColLetter: String(snapshot.criteria.dateColLetter || '').trim().slice(0, 10),
    colFHeader: String(headers.f || 'Coluna F').slice(0, 120),
    colGHeader: String(headers.g || 'Coluna G').slice(0, 120),
    colHHeader: String(headers.h || 'Coluna H').slice(0, 120),
    dateHeader: String(headers.d || 'Data').slice(0, 120),
    referenceMode: snapshot.criteria.referenceMode === 'file_max' ? 'file_max' : 'now',
    maxFileDateIso:
      maxFileTimestampMs && Number.isFinite(maxFileTimestampMs)
        ? new Date(maxFileTimestampMs).toISOString().slice(0, 35)
        : '',
    bucketsP: packSorterBucketsTsv(finalBuckets),
  };
}

export function rehydrateCloudSorterSnapshot(
  data: CloudSorterSnapshotDoc
): SorterSavedSnapshot {
  const resolvedBuckets = unpackSorterBucketsTsv(data.bucketsP, data.buckets);
  const maxFileTimestampMs = data.maxFileDateIso ? Date.parse(data.maxFileDateIso) : null;

  const criteria: SorterCriteriaConfig = {
    colFLetter: data.colFLetter || 'F',
    colGLetter: data.colGLetter || 'G',
    colHLetter: data.colHLetter || 'H',
    dateColLetter: data.dateColLetter || '',
    hasHeaderRow: Boolean(data.hasDetectedHeader),
    referenceMode: data.referenceMode === 'file_max' ? 'file_max' : 'now',
  };

  const resolvedDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.extractedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.extractedDate)
      ? data.extractedDate
      : null) ||
    getTodayIsoDate();

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: resolvedBuckets.length,
    colCount: 19,
    rows: [],
    hasDetectedHeader: Boolean(data.hasDetectedHeader),
    isCloudCompact: true,
    detectedMaxCalendarDate: resolvedDate,
  };

  return {
    id: data.id,
    label: data.label,
    extractedDate: resolvedDate,
    extractedAtIso: data.extractedAtIso,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.extractedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    criteria,
    maxFileTimestampMs:
      maxFileTimestampMs && Number.isFinite(maxFileTimestampMs) ? maxFileTimestampMs : null,
    cloudBuckets: resolvedBuckets,
    cloudSampleRows: [],
    cloudHeaders: {
      f: data.colFHeader || `Coluna ${criteria.colFLetter}`,
      g: data.colGHeader || `Coluna ${criteria.colGLetter}`,
      h: data.colHHeader || `Coluna ${criteria.colHLetter}`,
      d: data.dateHeader || (criteria.dateColLetter ? `Coluna ${criteria.dateColLetter}` : 'Sem data'),
    },
    isCloudCompact: true,
  };
}

export function hydrateSorterBundle(
  bundle: CloudTabSorterBundleDoc | null,
  extraOverflowSnapshots?: CloudSorterSnapshotDoc[]
): CloudSorterLoadResult {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return { exists: false, isPublished: false, ownerUid: null, snapshots: [] };
  }
  const combinedRaw = [
    ...(Array.isArray(extraOverflowSnapshots) ? extraOverflowSnapshots : []),
    ...bundle.snapshots,
  ];
  const rehydrated = combinedRaw.map((item) => rehydrateCloudSorterSnapshot(item));
  const deduped = deduplicateSorterSnapshotsByReportDate(rehydrated);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    formatVersion: bundle.formatVersion,
    snapshots: deduped,
    deletedIds: Array.isArray(bundle.deletedIds) ? bundle.deletedIds : undefined,
    clearedAtIso: bundle.clearedAtIso,
  };
}

const SORTER_OVERFLOW_CHUNK_MAX_BYTES = 560_000;
const sorterOverflowSessionCache = new Map<string, CloudSorterSnapshotDoc[]>();

function compactSorterSnapshotBuckets(snap: CloudSorterSnapshotDoc): CloudSorterSnapshotDoc {
  const source = unpackSorterBucketsTsv(snap.bucketsP, snap.buckets);
  const map = new Map<string, SorterCloudBucket>();
  for (const b of source) {
    const k = `${b.s}__${b.d}__${b.st || ''}`;
    const ex = map.get(k);
    if (ex) {
      ex.f += b.f;
      ex.g += b.g;
      ex.n += b.n;
      if (b.v !== undefined && Number.isFinite(b.v)) {
        ex.v = (ex.v || 0) + b.v;
      }
    } else {
      map.set(k, { ...b });
    }
  }
  const { buckets: _legacy, ...rest } = snap;
  return { ...rest, bucketsP: packSorterBucketsTsv(Array.from(map.values())) };
}

function splitSorterBundleWithOverflow(
  bundle: CloudTabSorterBundleDoc,
  limitBytes: number = MAX_DOC_BYTES
): {
  mainBundle: CloudTabSorterBundleDoc;
  overflowChunks: CloudSorterSnapshotDoc[][];
} {
  const direct: CloudTabSorterBundleDoc = {
    ...bundle,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(direct, limitBytes)) {
    return { mainBundle: direct, overflowChunks: [] };
  }

  const compacted = bundle.snapshots.map((snap) => compactSorterSnapshotBuckets(snap));
  const compactedBundle: CloudTabSorterBundleDoc = {
    ...bundle,
    snapshots: compacted,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(compactedBundle, limitBytes)) {
    return { mainBundle: compactedBundle, overflowChunks: [] };
  }

  // Keep newest snapshots in main doc, spill ALL older snapshots into overflow subcollection chunks (ZERO dropped!)
  const mainSnapshots: CloudSorterSnapshotDoc[] = [];
  let splitIdx = compacted.length;
  for (let i = compacted.length - 1; i >= 0; i--) {
    const candidateMain = [compacted[i]!, ...mainSnapshots];
    const testDoc: CloudTabSorterBundleDoc = {
      ...bundle,
      snapshots: candidateMain,
      overflowChunkCount: 1,
      overflowSig: '00000000000000000000000000000000',
    };
    if (fitsWithinByteLimit(testDoc, limitBytes) || mainSnapshots.length === 0) {
      mainSnapshots.unshift(compacted[i]!);
      splitIdx = i;
    } else {
      break;
    }
  }

  const olderSnapshots = compacted.slice(0, splitIdx);
  const overflowChunks: CloudSorterSnapshotDoc[][] = [];
  let currentChunk: CloudSorterSnapshotDoc[] = [];
  for (const snap of olderSnapshots) {
    const candidateChunk = [...currentChunk, snap];
    if (
      currentChunk.length > 0 &&
      (candidateChunk.length > MAX_ITEMS_PER_CHUNK_DOC ||
        !fitsWithinByteLimit({ snapshots: candidateChunk }, SORTER_OVERFLOW_CHUNK_MAX_BYTES))
    ) {
      overflowChunks.push(currentChunk);
      currentChunk = [snap];
    } else {
      currentChunk = candidateChunk;
    }
  }
  if (currentChunk.length > 0) {
    overflowChunks.push(currentChunk);
  }

  const overflowSig = olderSnapshots
    .map(
      (s) =>
        `${s.id}:${s.extractedDate}:${s.extractedAtIso}:${s.bucketsP?.length ?? s.buckets?.length ?? 0}`
    )
    .join('|')
    .slice(0, 300);

  return {
    mainBundle: {
      ...bundle,
      snapshots: mainSnapshots,
      overflowChunkCount: overflowChunks.length,
      overflowSig,
    },
    overflowChunks,
  };
}

export async function hydrateSorterBundleWithOverflow(
  docId: string,
  bundle: CloudTabSorterBundleDoc | null,
  forceServer = false
): Promise<CloudSorterLoadResult> {
  if (!bundle || !Array.isArray(bundle.snapshots)) {
    return hydrateSorterBundle(bundle);
  }
  const chunkCount = Number(bundle.overflowChunkCount) || 0;
  if (chunkCount <= 0) {
    return hydrateSorterBundle(bundle);
  }

  const sig = String(bundle.overflowSig || '');
  const cacheKey = `${docId}::${chunkCount}::${sig}`;
  if (!forceServer && sorterOverflowSessionCache.has(cacheKey)) {
    return hydrateSorterBundle(bundle, sorterOverflowSessionCache.get(cacheKey));
  }

  const snaps = await Promise.all(
    Array.from({ length: chunkCount }, (_, idx) =>
      readSingleDocQuietly(doc(db, 'panels', docId, 'sorter_overflow', `c${idx}`), forceServer)
    )
  );
  const overflowSnapshots: CloudSorterSnapshotDoc[] = [];
  for (const snap of snaps) {
    if (snap && snap.exists()) {
      const data = snap.data() as { snapshots?: CloudSorterSnapshotDoc[] };
      if (Array.isArray(data?.snapshots)) {
        overflowSnapshots.push(...data.snapshots);
      }
    }
  }
  sorterOverflowSessionCache.set(cacheKey, overflowSnapshots);
  return hydrateSorterBundle(bundle, overflowSnapshots);
}

export function readCachedCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID
): CloudSorterLoadResult | null {
  const docId = getTabDocIdForSorter(panelId);
  const cached = readLocalJson<CloudTabSorterBundleDoc>(`${LOCAL_CACHE_PREFIX}${docId}`);
  if (!cached) return null;
  return hydrateSorterBundle(cached);
}

export async function loadCloudSorterSnapshots(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudSorterLoadResult> {
  const docId = getTabDocIdForSorter(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudSorterLoadResult;
  }

  const ref = doc(db, 'panels', docId);
  const snap = await readSingleDocQuietly(ref, forceServer);

  if (snap && snap.exists()) {
    const raw = snap.data() as CloudTabSorterBundleDoc;
    writeLocalJson(cacheKey, raw);
    const hydrated = await hydrateSorterBundleWithOverflow(docId, raw, forceServer);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const localCached = readLocalJson<CloudTabSorterBundleDoc>(cacheKey);
  if (localCached) {
    const hydrated = await hydrateSorterBundleWithOverflow(docId, localCached, forceServer);
    sessionReadCache.set(docId, hydrated);
    return hydrated;
  }

  const empty: CloudSorterLoadResult = {
    exists: false,
    isPublished: false,
    ownerUid: null,
    snapshots: [],
  };
  sessionReadCache.set(docId, empty);
  return empty;
}

export async function publishSorterSnapshotsToCloud(
  panelId: string,
  snapshots: SorterSavedSnapshot[],
  ownerUid: string,
  deletedIds?: string[]
): Promise<Map<string, string>> {
  const docId = getTabDocIdForSorter(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const ordered = deduplicateSorterSnapshotsByReportDate(snapshots);
  const publishedHashes = new Map<string, string>();
  const compactItems: CloudSorterSnapshotDoc[] = [];

  for (let i = 0; i < ordered.length; i++) {
    const snap = ordered[i]!;
    const snapId = sanitizeFirestoreId(snap.id);
    const isLatest = i === ordered.length - 1;
    publishedHashes.set(snapId, computeSorterSnapshotHash(snap));
    compactItems.push(compactSorterSnapshotForCloud(snap, safePanelId, safeOwnerUid, isLatest));
  }

  const activeIds = new Set(compactItems.map((c) => sanitizeFirestoreId(c.id)));
  const cleanDeletedIds = Array.isArray(deletedIds)
    ? Array.from(
        new Set(deletedIds.map((d) => sanitizeFirestoreId(d)).filter((d) => d && !activeIds.has(d)))
      ).slice(-100)
    : [];

  const publishPayloadSig = [
    SORTER_BUNDLE_FORMAT_VERSION,
    Array.from(publishedHashes.values()).join('|'),
    cleanDeletedIds.join(','),
  ].join('::');

  if (lastPublishedTabPayloadSig.get(docId) === publishPayloadSig) {
    return publishedHashes;
  }

  const rawBundle: CloudTabSorterBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'sorter',
    ownerUid: safeOwnerUid,
    isPublished: true,
    formatVersion: SORTER_BUNDLE_FORMAT_VERSION,
    snapshots: compactItems,
    ...(cleanDeletedIds.length > 0 ? { deletedIds: cleanDeletedIds } : {}),
  };

  let { mainBundle, overflowChunks } = splitSorterBundleWithOverflow(rawBundle, MAX_DOC_BYTES);

  const buildSorterCommitOps = (
    targetMain: CloudTabSorterBundleDoc,
    targetOverflow: CloudSorterSnapshotDoc[][]
  ): BatchWriteOp[] => {
    const ops: BatchWriteOp[] = [];
    const nextOverflowSig = targetMain.overflowSig || '';
    const prevOverflowSig = getLastWrittenOverflowSig(docId);
    if (targetOverflow.length > 0 && (!nextOverflowSig || nextOverflowSig !== prevOverflowSig)) {
      targetOverflow.forEach((chunkSnapshots, chunkIdx) => {
        ops.push({
          ref: doc(db, 'panels', docId, 'sorter_overflow', `c${chunkIdx}`),
          data: {
            i: chunkIdx,
            total: targetOverflow.length,
            snapshots: chunkSnapshots,
          },
        });
      });
    }
    ops.push({
      ref: doc(db, 'panels', docId),
      data: targetMain as unknown as Record<string, unknown>,
    });
    ops.push(buildSyncMetadataOp('sorter', publishPayloadSig));
    return ops;
  };

  let writeRes = await commitBatchWrites(buildSorterCommitOps(mainBundle, overflowChunks));
  if (!writeRes.ok && writeRes.isSizeOrInvalidArg) {
    const fallback = splitSorterBundleWithOverflow(rawBundle, FALLBACK_MAX_DOC_BYTES);
    mainBundle = fallback.mainBundle;
    overflowChunks = fallback.overflowChunks;
    writeRes = await commitBatchWrites(buildSorterCommitOps(mainBundle, overflowChunks));
  }
  if (!writeRes.ok) {
    throw (
      writeRes.error ||
      new Error(
        writeRes.quotaExceeded
          ? 'resource-exhausted'
          : 'Falha ao publicar painel Sorter na nuvem.'
      )
    );
  }

  setLastWrittenOverflowSig(docId, mainBundle.overflowSig || '');
  lastPublishedTabPayloadSig.set(docId, publishPayloadSig);

  const allOverflow = overflowChunks.flat();
  if (overflowChunks.length > 0 && mainBundle.overflowSig) {
    sorterOverflowSessionCache.set(
      `${docId}::${overflowChunks.length}::${mainBundle.overflowSig}`,
      allOverflow
    );
  }
  writeLocalJson(cacheKey, mainBundle);
  sessionReadCache.set(docId, hydrateSorterBundle(mainBundle, allOverflow));

  return publishedHashes;
}

export async function clearCloudSorterSnapshots(panelId: string): Promise<void> {
  const docId = getTabDocIdForSorter(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  lastWrittenOverflowSigCache.delete(docId);
  lastPublishedTabPayloadSig.delete(docId);
  const clearedAtIso = new Date().toISOString();
  const emptyBundle: CloudTabSorterBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'sorter',
    ownerUid: 'panel_admin',
    isPublished: true,
    formatVersion: SORTER_BUNDLE_FORMAT_VERSION,
    snapshots: [],
    overflowChunkCount: 0,
    overflowSig: '',
    clearedAtIso,
  };
  sessionReadCache.set(docId, hydrateSorterBundle(emptyBundle));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(
    ref,
    emptyBundle as unknown as Record<string, unknown>,
    'sorter',
    `clear_${clearedAtIso}`
  );
}

// ============================================================================
// DE/PARA (1 único documento JSON em panels/depara_mapa)
// ============================================================================

export function computeGeneralStockMappingHash(
  mapping: GeneralStockMappingConfig | null
): string {
  if (!mapping) return 'none';
  return [
    sanitizeFirestoreId(mapping.id),
    mapping.fileName,
    mapping.sheetName,
    mapping.uploadedAtIso,
    mapping.rules.length,
  ].join(':');
}

function compactDeParaForSingleDoc(
  mapping: GeneralStockMappingConfig,
  ownerUid: string
): CloudDeParaDoc {
  // Pack each category's variations as a single newline-delimited string instead of string[]
  // so Firestore never creates 40,000+ array-contains index write entries per upload.
  const bucketsByCat = new Map<string, string[]>();
  const seenPerCat = new Map<string, Set<string>>();
  let approxBytes = 512;

  for (const r of mapping.rules) {
    const variation = nonEmptyTrimmed(r.variation, r.normalizedKey || 'POS', 100).replace(
      /[\r\n]+/g,
      ' '
    );
    const category = nonEmptyTrimmed(r.category, 'Posição de estoque', 40);
    let seen = seenPerCat.get(category);
    if (!seen) {
      seen = new Set<string>();
      seenPerCat.set(category, seen);
      bucketsByCat.set(category, []);
      approxBytes += category.length + 12;
    }
    if (seen.has(variation)) continue;
    const nextBytes = approxBytes + variation.length + 2;
    if (nextBytes > MAX_DOC_BYTES) break;
    seen.add(variation);
    bucketsByCat.get(category)!.push(variation);
    approxBytes = nextBytes;
  }

  const byCategoryP: Record<string, string> = {};
  for (const [cat, list] of bucketsByCat.entries()) {
    if (list.length > 0) {
      byCategoryP[cat] = list.join('\n');
    }
  }

  return {
    id: DEPARA_DOC_ID,
    isPublished: true,
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    fileName: nonEmptyTrimmed(mapping.fileName, 'de_para.xlsx', 200),
    sheetName: nonEmptyTrimmed(mapping.sheetName, 'ENDEREÇOS', 120),
    uploadedAtIso: nonEmptyTrimmed(mapping.uploadedAtIso, new Date().toISOString(), 50),
    ignoredRowsCount:
      Number.isFinite(mapping.ignoredRowsCount) && mapping.ignoredRowsCount >= 0
        ? mapping.ignoredRowsCount
        : 0,
    byCategoryP,
  };
}

export function rehydrateDeParaDoc(data: CloudDeParaDoc | null): GeneralStockMappingConfig | null {
  if (!data) return null;
  const rules: GeneralStockMappingRule[] = [];

  const pushCategoryVariation = (rawCat: string, cat: ReturnType<typeof normalizeCategoryName>, variation: string) => {
    if (!cat || typeof variation !== 'string' || !variation.trim()) return;
    const norm = normalizePlainText(variation);
    const compact = normalizeCompactKey(variation);
    const isImported =
      norm === 'IMPORTED' ||
      compact === 'IMPORTED' ||
      norm === 'IMPORTADO' ||
      compact === 'IMPORTADO' ||
      /^IMPORTED(?:[\s\-_].*)?$/.test(norm);
    const finalCat = isImported ? ('Importado' as const) : cat;
    rules.push({
      variation,
      normalizedKey: norm,
      compactKey: compact,
      category: finalCat,
      rawCategory: isImported ? 'Importado' : rawCat || cat,
    });
  };

  if (data.byCategoryP && typeof data.byCategoryP === 'object') {
    for (const [rawCat, packedList] of Object.entries(data.byCategoryP)) {
      const cat = normalizeCategoryName(rawCat);
      if (!cat || typeof packedList !== 'string' || !packedList.trim()) continue;
      for (const variation of packedList.split('\n')) {
        if (!variation) continue;
        pushCategoryVariation(rawCat, cat, variation);
      }
    }
  } else if (data.byCategory && typeof data.byCategory === 'object') {
    for (const [rawCat, variations] of Object.entries(data.byCategory)) {
      const cat = normalizeCategoryName(rawCat);
      if (!cat || !Array.isArray(variations)) continue;
      for (const variation of variations) {
        pushCategoryVariation(rawCat, cat, variation);
      }
    }
  } else if (Array.isArray(data.packedRules)) {
    for (const packed of data.packedRules) {
      if (typeof packed !== 'string') continue;
      const tabIdx = packed.indexOf('\t');
      if (tabIdx <= 0) continue;
      const variation = packed.slice(0, tabIdx);
      const rawCat = packed.slice(tabIdx + 1);
      const cat = normalizeCategoryName(rawCat);
      if (!cat) continue;
      rules.push({
        variation,
        normalizedKey: normalizePlainText(variation),
        compactKey: normalizeCompactKey(variation),
        category: cat,
        rawCategory: rawCat || cat,
      });
    }
  } else if (Array.isArray(data.rules)) {
    for (const r of data.rules) {
      const cat = normalizeCategoryName(r.c);
      if (!cat) continue;
      rules.push({
        variation: r.v,
        normalizedKey: r.k || normalizePlainText(r.v),
        compactKey: r.ck || normalizeCompactKey(r.v),
        category: cat,
        rawCategory: r.rc || cat,
      });
    }
  }

  if (rules.length === 0) return null;

  return {
    id: DEPARA_DOC_ID,
    fileName: data.fileName || 'Gestão - Posições Transitórias',
    sheetName: data.sheetName || 'ENDEREÇOS',
    uploadedAtIso: data.uploadedAtIso || new Date().toISOString(),
    rules,
    ignoredRowsCount: data.ignoredRowsCount || 0,
  };
}

export function readCachedDeParaMapping(): GeneralStockMappingConfig | null {
  const cached = readLocalJson<CloudDeParaDoc>(DEPARA_LOCAL_CACHE_KEY);
  return rehydrateDeParaDoc(cached);
}

export async function loadCloudDeParaMapping(
  forceServer = false
): Promise<GeneralStockMappingConfig | null> {
  if (!forceServer && sessionReadCache.has(DEPARA_DOC_ID)) {
    return (sessionReadCache.get(DEPARA_DOC_ID) as GeneralStockMappingConfig | null) ?? null;
  }

  const ref = doc(db, 'panels', DEPARA_DOC_ID);
  const snap = await readSingleDocQuietly(ref, forceServer);
  if (snap && snap.exists()) {
    const raw = snap.data() as CloudDeParaDoc;
    writeLocalJson(DEPARA_LOCAL_CACHE_KEY, raw);
    const hydrated = rehydrateDeParaDoc(raw);
    sessionReadCache.set(DEPARA_DOC_ID, hydrated);
    return hydrated;
  }

  const localCached = readCachedDeParaMapping();
  sessionReadCache.set(DEPARA_DOC_ID, localCached);
  return localCached;
}

export async function saveCloudDeParaMapping(
  mapping: GeneralStockMappingConfig,
  ownerUid: string
): Promise<boolean> {
  const mappingHash = computeGeneralStockMappingHash(mapping);
  const payload = compactDeParaForSingleDoc(mapping, ownerUid);
  writeLocalJson(DEPARA_LOCAL_CACHE_KEY, payload);
  sessionReadCache.set(DEPARA_DOC_ID, rehydrateDeParaDoc(payload));

  if (lastPublishedTabPayloadSig.get(DEPARA_DOC_ID) === mappingHash) {
    return true;
  }

  const ref = doc(db, 'panels', DEPARA_DOC_ID);
  const ok = await writeSingleDocQuietly(
    ref,
    payload as unknown as Record<string, unknown>,
    'depara_mapa',
    mappingHash
  );
  if (ok) {
    lastPublishedTabPayloadSig.set(DEPARA_DOC_ID, mappingHash);
  }
  return ok;
}

// ============================================================================
// EXPEDIÇÃO · DE/PARA DESTINOS COLUNA I (panels/expedicao_destinos_depara)
// ============================================================================

export interface CloudExpedicaoDestinoDeParaDoc {
  id: string;
  isPublished: boolean;
  ownerUid: string;
  fileName: string;
  sheetName: string;
  uploadedAtIso: string;
  cleared?: boolean;
  rulesP: string; // packed "code\tlabel[\textra]\n..."
}

function compactExpedicaoDestinoDeParaForSingleDoc(
  mapping: ExpedicaoDestinoMappingConfig,
  ownerUid: string
): CloudExpedicaoDestinoDeParaDoc {
  const lines: string[] = [];
  const seen = new Set<string>();
  let approxBytes = 512;

  for (const r of mapping.rules) {
    const code = normalizeDestinoCodeKey(r.code).replace(/[\t\r\n]+/g, ' ').trim();
    const label = (r.label || '').replace(/[\t\r\n]+/g, ' ').trim().slice(0, 120);
    const extra = (r.extra || '').replace(/[\t\r\n]+/g, ' ').trim().slice(0, 80);
    if (!code || !label || seen.has(code)) continue;
    const line = extra ? `${code}\t${label}\t${extra}` : `${code}\t${label}`;
    const nextBytes = approxBytes + line.length + 2;
    if (nextBytes > MAX_DOC_BYTES) break;
    seen.add(code);
    lines.push(line);
    approxBytes = nextBytes;
  }

  return {
    id: EXP_DESTINOS_DEPARA_DOC_ID,
    isPublished: true,
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    fileName: nonEmptyTrimmed(mapping.fileName, 'depara_destinos.xlsx', 200),
    sheetName: nonEmptyTrimmed(mapping.sheetName, 'DePara', 120),
    uploadedAtIso: nonEmptyTrimmed(mapping.uploadedAtIso, new Date().toISOString(), 50),
    cleared: false,
    rulesP: lines.join('\n'),
  };
}

export function rehydrateExpedicaoDestinoDeParaDoc(
  data: CloudExpedicaoDestinoDeParaDoc | null | undefined
): ExpedicaoDestinoMappingConfig | null {
  if (!data || data.cleared || typeof data.rulesP !== 'string' || !data.rulesP.trim()) {
    return null;
  }

  const rules: ExpedicaoDestinoMappingRule[] = [];
  const seen = new Set<string>();
  for (const rawLine of data.rulesP.split('\n')) {
    if (!rawLine) continue;
    const parts = rawLine.split('\t');
    const code = normalizeDestinoCodeKey(parts[0] || '');
    const label = (parts[1] || '').trim();
    const extra = (parts[2] || '').trim();
    if (!code || !label || seen.has(code)) continue;
    seen.add(code);
    rules.push({
      code,
      label,
      ...(extra ? { extra } : {}),
    });
  }

  if (rules.length === 0) return null;

  return {
    fileName: data.fileName || 'depara_destinos.xlsx',
    sheetName: data.sheetName || 'DePara',
    uploadedAtIso: data.uploadedAtIso || new Date().toISOString(),
    rules,
  };
}

export function readCachedExpedicaoDestinoMapping(): ExpedicaoDestinoMappingConfig | null {
  const cached = readLocalJson<CloudExpedicaoDestinoDeParaDoc>(EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY);
  return rehydrateExpedicaoDestinoDeParaDoc(cached);
}

export async function loadCloudExpedicaoDestinoMapping(
  forceServer = false
): Promise<ExpedicaoDestinoMappingConfig | null> {
  if (!forceServer && sessionReadCache.has(EXP_DESTINOS_DEPARA_DOC_ID)) {
    return (
      (sessionReadCache.get(EXP_DESTINOS_DEPARA_DOC_ID) as ExpedicaoDestinoMappingConfig | null) ??
      null
    );
  }

  const ref = doc(db, 'panels', EXP_DESTINOS_DEPARA_DOC_ID);
  const snap = await readSingleDocQuietly(ref, forceServer);
  if (snap && snap.exists()) {
    const raw = snap.data() as CloudExpedicaoDestinoDeParaDoc;
    if (raw.cleared || !raw.rulesP) {
      removeLocalJson(EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY);
      sessionReadCache.set(EXP_DESTINOS_DEPARA_DOC_ID, null);
      return null;
    }
    writeLocalJson(EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY, raw);
    const hydrated = rehydrateExpedicaoDestinoDeParaDoc(raw);
    sessionReadCache.set(EXP_DESTINOS_DEPARA_DOC_ID, hydrated);
    return hydrated;
  }

  const localCached = readCachedExpedicaoDestinoMapping();
  sessionReadCache.set(EXP_DESTINOS_DEPARA_DOC_ID, localCached);
  return localCached;
}

export async function saveCloudExpedicaoDestinoMapping(
  mapping: ExpedicaoDestinoMappingConfig,
  ownerUid: string
): Promise<boolean> {
  const payload = compactExpedicaoDestinoDeParaForSingleDoc(mapping, ownerUid);
  const sig = `${payload.fileName}:${payload.uploadedAtIso}:${payload.rulesP.length}`;
  writeLocalJson(EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY, payload);
  sessionReadCache.set(EXP_DESTINOS_DEPARA_DOC_ID, rehydrateExpedicaoDestinoDeParaDoc(payload));

  if (lastPublishedTabPayloadSig.get(EXP_DESTINOS_DEPARA_DOC_ID) === sig) {
    return true;
  }

  const ref = doc(db, 'panels', EXP_DESTINOS_DEPARA_DOC_ID);
  const ok = await writeSingleDocQuietly(
    ref,
    payload as unknown as Record<string, unknown>,
    'expedicao_destinos_depara',
    sig
  );
  if (ok) {
    lastPublishedTabPayloadSig.set(EXP_DESTINOS_DEPARA_DOC_ID, sig);
  }
  return ok;
}

export async function clearCloudExpedicaoDestinoMapping(ownerUid = 'panel_admin'): Promise<void> {
  removeLocalJson(EXP_DESTINOS_DEPARA_LOCAL_CACHE_KEY);
  sessionReadCache.set(EXP_DESTINOS_DEPARA_DOC_ID, null);
  lastPublishedTabPayloadSig.delete(EXP_DESTINOS_DEPARA_DOC_ID);

  const clearedIso = new Date().toISOString();
  const emptyPayload: CloudExpedicaoDestinoDeParaDoc = {
    id: EXP_DESTINOS_DEPARA_DOC_ID,
    isPublished: true,
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    fileName: '',
    sheetName: '',
    uploadedAtIso: clearedIso,
    cleared: true,
    rulesP: '',
  };
  const ref = doc(db, 'panels', EXP_DESTINOS_DEPARA_DOC_ID);
  await writeSingleDocQuietly(
    ref,
    emptyPayload as unknown as Record<string, unknown>,
    'expedicao_destinos_depara',
    `clear_${clearedIso}`
  );
}

// ============================================================================
// ESTOQUE GERAL (1 único documento para a aba + 1 único documento panels/depara_mapa)
// ============================================================================

export function computeGeneralStockReportHash(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null
): string {
  const sheetName =
    report.workbook.sheets[report.selectedSheetIndex]?.name ||
    report.workbook.sheets[0]?.name ||
    '';
  let bucketSig = 'raw';
  if (Array.isArray(report.cloudBuckets) && report.cloudBuckets.length > 0) {
    let totalL = 0;
    let totalM = 0;
    let posStockL = 0;
    for (const b of report.cloudBuckets) {
      const ql = Number.isFinite(b.ql) ? b.ql : 0;
      const qm = Number.isFinite(b.qm) ? b.qm : 0;
      totalL += ql;
      totalM += qm;
      if ((b.c || '').trim() === 'Posição de estoque') {
        posStockL += ql;
      }
    }
    bucketSig = `${Math.round(totalL)}_${Math.round(totalM)}_${Math.round(posStockL)}`;
  }
  return [
    GENERAL_STOCK_BUNDLE_FORMAT_VERSION,
    sanitizeFirestoreId(report.id),
    getGeneralStockReportDateKey(report),
    sheetName,
    report.selectedSheetIndex,
    report.workbook.fileName,
    report.workbook.fileSize,
    report.uploadedAtIso || '',
    bucketSig,
    computeGeneralStockMappingHash(mapping),
  ].join(':');
}

function aggregateGeneralBucketsByDateAndCategory(
  buckets: GeneralStockCloudBucket[]
): GeneralStockCloudBucket[] {
  // Agrupa exclusivamente por (Data da Coluna S, FASE) — zero linhas brutas do Excel
  const grouped = new Map<string, GeneralStockCloudBucket>();
  for (const b of buckets) {
    const cat = (b.c || '').trim();
    const posLabel =
      cat.toLowerCase() === 'sem endereço'
        ? '(Coluna C vazia)'
        : cat === 'Importado'
          ? 'Importado'
          : cat || b.p.slice(0, 48);
    const key = cat ? `${b.d}__CAT__${cat}` : `${b.d}__UNMAPPED__${b.p.slice(0, 48)}`;
    const existing = grouped.get(key);
    if (existing) {
      existing.ql += b.ql;
      existing.qm += b.qm;
      existing.n += b.n;
    } else {
      grouped.set(key, {
        d: b.d,
        l: b.l,
        s: b.s,
        cd: b.cd,
        p: posLabel,
        c: cat,
        ql: b.ql,
        qm: b.qm,
        n: b.n,
      });
    }
  }
  return Array.from(grouped.values());
}

function isoDateKeyToSortMs(dateKey: string, isCalendarDate: boolean): number {
  if (isCalendarDate && /^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    const y = Number(dateKey.slice(0, 4));
    const m = Number(dateKey.slice(5, 7));
    const d = Number(dateKey.slice(8, 10));
    return Date.UTC(y, m - 1, d);
  }
  return dateKey === '__sem_data__' ? Number.MAX_SAFE_INTEGER : Number.MAX_SAFE_INTEGER - 1;
}

function collapseUnmappedSummaryBuckets(
  buckets: GeneralStockCloudBucket[]
): GeneralStockCloudBucket[] {
  const grouped = new Map<string, GeneralStockCloudBucket>();
  for (const b of buckets) {
    const cat = (b.c || '').trim();
    const key = `${b.d}__${b.cd ? '1' : '0'}__${cat}`;
    const existing = grouped.get(key);
    if (existing) {
      existing.ql += b.ql;
      existing.qm += b.qm;
      existing.n += b.n;
    } else {
      const posLabel =
        cat.toLowerCase() === 'sem endereço'
          ? '(Coluna C vazia)'
          : cat === 'Importado'
            ? 'Importado'
            : cat || 'Não mapeado';
      grouped.set(key, {
        d: b.d,
        l: b.l,
        s: b.s,
        cd: b.cd,
        p: posLabel,
        c: cat,
        ql: b.ql,
        qm: b.qm,
        n: b.n,
      });
    }
  }
  return Array.from(grouped.values());
}

function packGeneralBuckets(
  buckets: GeneralStockCloudBucket[],
  forceCollapseUnmapped = false
): { cats: string[]; packedBuckets: string } {
  const unmappedCount = buckets.reduce((acc, b) => acc + ((b.c || '').trim() ? 0 : 1), 0);
  const source =
    forceCollapseUnmapped || unmappedCount > 40
      ? collapseUnmappedSummaryBuckets(buckets)
      : buckets;

  const cats: string[] = [];
  const catIdxMap = new Map<string, number>();
  const lines: string[] = [];

  for (const b of source) {
    const cat = (b.c || '').trim();
    let catIdx = -1;
    if (cat) {
      const existingIdx = catIdxMap.get(cat);
      if (existingIdx !== undefined) {
        catIdx = existingIdx;
      } else {
        catIdx = cats.length;
        cats.push(cat);
        catIdxMap.set(cat, catIdx);
      }
    }
    const d = (b.d || '__sem_data__').replace(/[\t\r\n]+/g, ' ').trim();
    const cdFlag = b.cd ? '1' : '0';
    const ql = Math.round((Number.isFinite(b.ql) ? b.ql : 0) * 100) / 100;
    const qm = Math.round((Number.isFinite(b.qm) ? b.qm : 0) * 100) / 100;
    const n = Math.round(Number.isFinite(b.n) ? b.n : 0);

    if (catIdx >= 0) {
      lines.push(`${d}\t${cdFlag}\t${catIdx}\t${ql}\t${qm}\t${n}`);
    } else {
      const rawPos = (b.p || '').replace(/[\t\r\n]+/g, ' ').trim().slice(0, 48);
      if (rawPos && rawPos !== 'Não mapeado') {
        lines.push(`${d}\t${cdFlag}\t-1\t${ql}\t${qm}\t${n}\t${rawPos}`);
      } else {
        lines.push(`${d}\t${cdFlag}\t-1\t${ql}\t${qm}\t${n}`);
      }
    }
  }

  return { cats, packedBuckets: lines.join('\n') };
}

function unpackGeneralBuckets(
  packedBuckets: string,
  cats: string[]
): GeneralStockCloudBucket[] {
  if (!packedBuckets || packedBuckets.trim() === '') return [];
  const out: GeneralStockCloudBucket[] = [];
  const lines = packedBuckets.split('\n');
  for (const line of lines) {
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length < 6) continue;
    const d = parts[0] || '__sem_data__';
    const cd = parts[1] === '1';
    const catIdx = Number(parts[2]);
    const ql = Number(parts[3]) || 0;
    const qm = Number(parts[4]) || 0;
    const n = Number(parts[5]) || 0;
    const cat = Number.isInteger(catIdx) && catIdx >= 0 && catIdx < cats.length ? cats[catIdx]! : '';
    const rawPos = parts[6] || '';
    const posLabel =
      cat.toLowerCase() === 'sem endereço'
        ? '(Coluna C vazia)'
        : cat === 'Importado'
          ? 'Importado'
          : cat || rawPos || 'Não mapeado';
    const label = cd
      ? formatIsoDatePtBr(d) || d
      : d === '__sem_data__'
        ? 'Sem data'
        : d;
    out.push({
      d,
      l: label,
      s: isoDateKeyToSortMs(d, cd),
      cd,
      p: posLabel,
      c: cat,
      ql,
      qm,
      n,
    });
  }
  return out;
}

export function compactGeneralStockReportForCloud(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  panelId: string,
  ownerUid: string
): CloudGeneralStockReportDoc {
  const sheet =
    report.workbook.sheets[report.selectedSheetIndex] || report.workbook.sheets[0];

  const { headers, buckets } = buildGeneralStockCloudPayloadData(report, mapping);
  const summaryBuckets = aggregateGeneralBucketsByDateAndCategory(buckets);
  const { cats, packedBuckets } = packGeneralBuckets(summaryBuckets);

  const rawFileSize = Number(report.workbook.fileSize);
  const detectedDate = nonEmptyTrimmed(
    getGeneralStockReportDateKey(report) || getReportDefaultIsoDate(report),
    getTodayIsoDate(),
    20
  );

  return {
    id: sanitizeFirestoreId(report.id),
    panelId: sanitizeFirestoreId(panelId).slice(0, 64),
    ownerUid: sanitizeFirestoreId(ownerUid || 'panel_admin'),
    isPublished: true,
    label: nonEmptyTrimmed(report.label || report.workbook.fileName, 'Estoque Geral', 200),
    fileName: nonEmptyTrimmed(report.workbook.fileName, 'relatorio_cda.xlsx', 200),
    fileSize: Number.isFinite(rawFileSize) && rawFileSize >= 0 ? rawFileSize : 0,
    extension: nonEmptyTrimmed(report.workbook.extension, 'xlsx', 20),
    sheetName: nonEmptyTrimmed(sheet?.name, 'Planilha1', 120),
    selectedSheetIndex:
      Number.isFinite(report.selectedSheetIndex) && report.selectedSheetIndex >= 0
        ? report.selectedSheetIndex
        : 0,
    detectedDate,
    uploadedAtIso: nonEmptyTrimmed(report.uploadedAtIso, new Date().toISOString(), 50),
    colPosHeader: String(headers.pos || 'Posição').slice(0, 120),
    colLHeader: String(headers.colL || 'Coluna L').slice(0, 120),
    colMHeader: String(headers.colM || 'Coluna M').slice(0, 120),
    colNHeader: String(headers.colN || 'Diferença').slice(0, 120),
    cats,
    packedBuckets,
  };
}

export function rehydrateCloudGeneralStockReport(
  data: CloudGeneralStockReportDoc
): GeneralStockFileRecord {
  const resolvedDate =
    detectIsoDateFromFilename(data.fileName) ||
    detectIsoDateFromFilename(data.label) ||
    (data.detectedDate && /^\d{4}-\d{2}-\d{2}$/.test(data.detectedDate)
      ? data.detectedDate
      : null) ||
    getTodayIsoDate();

  const resolvedBuckets =
    typeof data.packedBuckets === 'string' && data.packedBuckets.length > 0
      ? unpackGeneralBuckets(data.packedBuckets, Array.isArray(data.cats) ? data.cats : [])
      : Array.isArray(data.buckets)
        ? data.buckets
        : [];

  const sheet: ParsedSheetData = {
    name: data.sheetName || 'Planilha1',
    rowCount: resolvedBuckets.length,
    colCount: 14,
    rows: [],
    hasDetectedHeader: true,
    isCloudCompact: true,
    detectedMaxCalendarDate: resolvedDate,
  };

  return {
    id: data.id,
    label: data.label,
    uploadedAtIso: data.uploadedAtIso,
    detectedDate: resolvedDate,
    workbook: {
      fileName: data.fileName,
      fileSize: data.fileSize,
      extension: data.extension,
      loadedAt: data.uploadedAtIso,
      sheets: [sheet],
    },
    selectedSheetIndex: 0,
    cloudBuckets: resolvedBuckets,
    cloudSampleRows: [],
    cloudHeaders: {
      pos: data.colPosHeader || 'Posição',
      colL: data.colLHeader || 'Coluna L',
      colM: data.colMHeader || 'Coluna M',
      colN: data.colNHeader || 'Diferença',
    },
    isCloudCompact: true,
    ...(data.detailMeta && data.detailMeta.chunkCount > 0
      ? { cloudDetailMeta: data.detailMeta }
      : {}),
  };
}

export function hydrateGeneralBundle(
  bundle: CloudTabGeneralStockBundleDoc | null,
  mapping: GeneralStockMappingConfig | null,
  extraOverflowReports?: CloudGeneralStockReportDoc[]
): CloudGeneralStockLoadResult {
  if (!bundle || !Array.isArray(bundle.reports)) {
    return {
      exists: Boolean(mapping),
      isPublished: Boolean(mapping),
      ownerUid: null,
      reports: [],
      mapping,
    };
  }
  const combinedRaw = [
    ...(Array.isArray(extraOverflowReports) ? extraOverflowReports : []),
    ...bundle.reports,
  ];
  const reports: GeneralStockFileRecord[] = [];
  for (const item of combinedRaw) {
    const rehydrated = rehydrateCloudGeneralStockReport(item);
    if (!isInvalidLegacyGeneralDemoReport(rehydrated)) {
      reports.push(rehydrated);
    }
  }
  const deduped = deduplicateGeneralStockFilesByReportDate(reports);
  return {
    exists: true,
    isPublished: Boolean(bundle.isPublished ?? true),
    ownerUid: bundle.ownerUid || null,
    formatVersion: bundle.formatVersion,
    reports: sortGeneralStockFilesChronologically(deduped),
    mapping,
    deletedIds: Array.isArray(bundle.deletedIds) ? bundle.deletedIds : undefined,
    clearedAtIso: bundle.clearedAtIso,
  };
}

const GENERAL_OVERFLOW_CHUNK_MAX_BYTES = 620_000;
const generalOverflowSessionCache = new Map<string, CloudGeneralStockReportDoc[]>();

function splitGeneralBundleWithOverflow(
  bundle: CloudTabGeneralStockBundleDoc,
  limitBytes: number = MAX_DOC_BYTES
): {
  mainBundle: CloudTabGeneralStockBundleDoc;
  overflowChunks: CloudGeneralStockReportDoc[][];
} {
  const direct: CloudTabGeneralStockBundleDoc = {
    ...bundle,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(direct, limitBytes)) {
    return { mainBundle: direct, overflowChunks: [] };
  }

  // Step 1: Force-collapse any remaining unmapped per-position buckets across all reports
  const collapsedReports = bundle.reports.map((rep) => {
    const rawBuckets =
      typeof rep.packedBuckets === 'string' && rep.packedBuckets.length > 0
        ? unpackGeneralBuckets(rep.packedBuckets, Array.isArray(rep.cats) ? rep.cats : [])
        : Array.isArray(rep.buckets)
          ? rep.buckets
          : [];
    const { cats, packedBuckets } = packGeneralBuckets(rawBuckets, true);
    const { buckets: _legacy, ...rest } = rep;
    return { ...rest, cats, packedBuckets };
  });

  const collapsedBundle: CloudTabGeneralStockBundleDoc = {
    ...bundle,
    reports: collapsedReports,
    overflowChunkCount: 0,
    overflowSig: '',
  };
  if (fitsWithinByteLimit(collapsedBundle, limitBytes)) {
    return { mainBundle: collapsedBundle, overflowChunks: [] };
  }

  // Step 2: Keep newest reports in main doc, spill older reports to overflow subcollection chunks (ZERO reports dropped!)
  const mainReports: CloudGeneralStockReportDoc[] = [];
  let splitIdx = collapsedReports.length;
  for (let i = collapsedReports.length - 1; i >= 0; i--) {
    const candidateMain = [collapsedReports[i]!, ...mainReports];
    const testDoc: CloudTabGeneralStockBundleDoc = {
      ...bundle,
      reports: candidateMain,
      overflowChunkCount: 1,
      overflowSig: '00000000000000000000000000000000',
    };
    if (fitsWithinByteLimit(testDoc, limitBytes) || mainReports.length === 0) {
      mainReports.unshift(collapsedReports[i]!);
      splitIdx = i;
    } else {
      break;
    }
  }

  const olderReports = collapsedReports.slice(0, splitIdx);
  const overflowChunks: CloudGeneralStockReportDoc[][] = [];
  let currentChunk: CloudGeneralStockReportDoc[] = [];

  for (const rep of olderReports) {
    const candidateChunk = [...currentChunk, rep];
    if (
      currentChunk.length > 0 &&
      !fitsWithinByteLimit({ reports: candidateChunk }, GENERAL_OVERFLOW_CHUNK_MAX_BYTES)
    ) {
      overflowChunks.push(currentChunk);
      currentChunk = [rep];
    } else {
      currentChunk = candidateChunk;
    }
  }
  if (currentChunk.length > 0) {
    overflowChunks.push(currentChunk);
  }

  const overflowSig = olderReports
    .map((r) => `${r.id}:${r.detectedDate}:${r.uploadedAtIso}:${r.packedBuckets?.length || 0}`)
    .join('|')
    .slice(0, 300);

  return {
    mainBundle: {
      ...bundle,
      reports: mainReports,
      overflowChunkCount: overflowChunks.length,
      overflowSig,
    },
    overflowChunks,
  };
}

export async function hydrateGeneralBundleWithOverflow(
  docId: string,
  bundle: CloudTabGeneralStockBundleDoc | null,
  mapping: GeneralStockMappingConfig | null,
  forceServer = false
): Promise<CloudGeneralStockLoadResult> {
  if (!bundle || !Array.isArray(bundle.reports)) {
    return hydrateGeneralBundle(bundle, mapping);
  }
  const chunkCount = Number(bundle.overflowChunkCount) || 0;
  if (chunkCount <= 0) {
    return hydrateGeneralBundle(bundle, mapping);
  }

  const sig = String(bundle.overflowSig || '');
  const cacheKey = `${docId}::${chunkCount}::${sig}`;
  if (!forceServer && generalOverflowSessionCache.has(cacheKey)) {
    return hydrateGeneralBundle(bundle, mapping, generalOverflowSessionCache.get(cacheKey));
  }

  const snaps = await Promise.all(
    Array.from({ length: chunkCount }, (_, idx) =>
      readSingleDocQuietly(doc(db, 'panels', docId, 'report_overflow', `c${idx}`), forceServer)
    )
  );
  const overflowReports: CloudGeneralStockReportDoc[] = [];
  for (const snap of snaps) {
    if (snap && snap.exists()) {
      const data = snap.data() as { reports?: CloudGeneralStockReportDoc[] };
      if (Array.isArray(data?.reports)) {
        overflowReports.push(...data.reports);
      }
    }
  }
  generalOverflowSessionCache.set(cacheKey, overflowReports);
  return hydrateGeneralBundle(bundle, mapping, overflowReports);
}

export function readCachedCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID
): CloudGeneralStockLoadResult | null {
  const docId = getTabDocIdForGeneralStock(panelId);
  const cachedBundle = readLocalJson<CloudTabGeneralStockBundleDoc>(
    `${LOCAL_CACHE_PREFIX}${docId}`
  );
  const cachedMapping = readCachedDeParaMapping();
  if (!cachedBundle && !cachedMapping) return null;
  return hydrateGeneralBundle(cachedBundle, cachedMapping);
}

export async function loadCloudGeneralStock(
  panelId: string = DEFAULT_PANEL_ID,
  forceServer = false
): Promise<CloudGeneralStockLoadResult> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  if (!forceServer && sessionReadCache.has(docId)) {
    return sessionReadCache.get(docId) as CloudGeneralStockLoadResult;
  }

  // At most 1 read for Estoque Geral tab doc + 1 read for panels/depara_mapa (+ overflow chunks only if > 860KB)
  const tabRef = doc(db, 'panels', docId);
  const [tabSnap, cloudMapping] = await Promise.all([
    readSingleDocQuietly(tabRef, forceServer),
    loadCloudDeParaMapping(forceServer),
  ]);

  let bundle: CloudTabGeneralStockBundleDoc | null = null;
  if (tabSnap && tabSnap.exists()) {
    bundle = tabSnap.data() as CloudTabGeneralStockBundleDoc;
    writeLocalJson(cacheKey, bundle);
  } else {
    bundle = readLocalJson<CloudTabGeneralStockBundleDoc>(cacheKey);
  }

  const hydrated = await hydrateGeneralBundleWithOverflow(docId, bundle, cloudMapping, forceServer);
  sessionReadCache.set(docId, hydrated);
  return hydrated;
}

const DETAIL_CHUNK_MAX_CHARS = 480_000;
const DETAIL_MAX_CHUNKS_PER_REPORT = 8;
const DETAIL_UPLOADED_MANIFEST_KEY = 'transitolog_general_detail_manifest_v2';
const generalDetailSessionCache = new Map<
  string,
  { buckets: GeneralStockCloudBucket[]; pltIlpnPacked?: string }
>();

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    const slice = bytes.subarray(i, Math.min(i + step, bytes.length));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function base64ToUint8(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function compressUtf8ToBase64(
  text: string
): Promise<{ b64: string; compressed: boolean }> {
  const encoded = new TextEncoder().encode(text);
  if (typeof CompressionStream !== 'undefined') {
    try {
      const cs = new CompressionStream('gzip');
      const writer = cs.writable.getWriter();
      const writePromise = writer.write(encoded).then(() => writer.close());
      const compressedBuf = await new Response(cs.readable).arrayBuffer();
      await writePromise;
      return { b64: uint8ToBase64(new Uint8Array(compressedBuf)), compressed: true };
    } catch {
      // Fallback to uncompressed base64
    }
  }
  return { b64: uint8ToBase64(encoded), compressed: false };
}

async function decompressBase64ToUtf8(b64: string, compressed: boolean): Promise<string> {
  const bytes = base64ToUint8(b64);
  if (compressed && typeof DecompressionStream !== 'undefined') {
    const ds = new DecompressionStream('gzip');
    const writer = ds.writable.getWriter();
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const writePromise = writer.write(copy).then(() => writer.close());
    const decompressedBuf = await new Response(ds.readable).arrayBuffer();
    await writePromise;
    return new TextDecoder().decode(decompressedBuf);
  }
  return new TextDecoder().decode(bytes);
}

async function prepareGeneralReportDetailChunkOps(
  docId: string,
  repId: string,
  detailSig: string,
  buckets: GeneralStockCloudBucket[],
  pltIlpnPacked?: string,
  existingMeta?: GeneralStockCloudDetailMeta
): Promise<{
  meta?: GeneralStockCloudDetailMeta;
  ops: BatchWriteOp[];
  manifestEntry?: GeneralStockCloudDetailMeta;
  cacheEntry?: { buckets: GeneralStockCloudBucket[]; pltIlpnPacked?: string };
}> {
  if (isFirestoreQuotaExceeded()) return { meta: existingMeta, ops: [] };

  // Skip re-uploading unchanged detail chunks if either the report's existing cloudDetailMeta
  // or local manifest already matches this exact detailSig.
  if (
    existingMeta &&
    (existingMeta.sig === detailSig || existingMeta.sig === `${detailSig}::no_plt`) &&
    existingMeta.chunkCount > 0
  ) {
    return { meta: existingMeta, ops: [] };
  }

  const manifest =
    readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(DETAIL_UPLOADED_MANIFEST_KEY) || {};
  const existing = manifest[repId];
  if (
    existing &&
    (existing.sig === detailSig || existing.sig === `${detailSig}::no_plt`) &&
    existing.chunkCount > 0
  ) {
    return { meta: existing, ops: [] };
  }

  // Sort packed lines before gzip so repeated positions/PLTs/commodities/departments compress much better
  const sortedPltIlpn =
    pltIlpnPacked && pltIlpnPacked.trim() !== ''
      ? pltIlpnPacked.split('\n').sort().join('\n')
      : '';

  let effectiveSig = detailSig;
  let includedPltIlpn = Boolean(sortedPltIlpn);
  let payloadJson = JSON.stringify({
    v: 1,
    buckets,
    pltIlpnPacked: sortedPltIlpn,
  });
  let { b64, compressed } = await compressUtf8ToBase64(payloadJson);

  // Safety cap: up to 8 chunks (each <= 480 KB base64, safely under 1 MiB Firestore doc limit).
  if (Math.ceil(b64.length / DETAIL_CHUNK_MAX_CHARS) > DETAIL_MAX_CHUNKS_PER_REPORT) {
    includedPltIlpn = false;
    effectiveSig = `${detailSig}::no_plt`;
    payloadJson = JSON.stringify({ v: 1, buckets, pltIlpnPacked: '' });
    ({ b64, compressed } = await compressUtf8ToBase64(payloadJson));
  }

  const chunkCount = Math.ceil(b64.length / DETAIL_CHUNK_MAX_CHARS);
  if (chunkCount <= 0 || chunkCount > DETAIL_MAX_CHUNKS_PER_REPORT) {
    return { meta: existingMeta, ops: [] };
  }

  const ops: BatchWriteOp[] = [];
  for (let i = 0; i < chunkCount; i++) {
    const chunkData = b64.slice(i * DETAIL_CHUNK_MAX_CHARS, (i + 1) * DETAIL_CHUNK_MAX_CHARS);
    ops.push({
      ref: doc(db, 'panels', docId, 'report_details', `${repId}__c${i}`),
      data: {
        i,
        total: chunkCount,
        sig: effectiveSig,
        compressed,
        data: chunkData,
      },
    });
  }

  const meta: GeneralStockCloudDetailMeta = {
    docPrefix: repId,
    chunkCount,
    compressed,
    sig: effectiveSig,
  };
  return {
    meta,
    ops,
    manifestEntry: meta,
    cacheEntry: {
      buckets,
      ...(includedPltIlpn ? { pltIlpnPacked: sortedPltIlpn } : {}),
    },
  };
}

export async function loadCloudGeneralStockReportDetail(
  report: GeneralStockFileRecord,
  panelId: string = DEFAULT_PANEL_ID
): Promise<{ buckets: GeneralStockCloudBucket[]; pltIlpnPacked?: string } | null> {
  const meta = report.cloudDetailMeta;
  if (!meta || !meta.docPrefix || !meta.chunkCount || meta.chunkCount <= 0) {
    return null;
  }
  const cacheKey = `${meta.docPrefix}::${meta.sig}`;
  if (generalDetailSessionCache.has(cacheKey)) {
    return generalDetailSessionCache.get(cacheKey) || null;
  }
  if (isFirestoreQuotaExceeded()) return null;

  const docId = getTabDocIdForGeneralStock(panelId);
  const readChunk = async (idx: number, forceServer: boolean) => {
    const chunkRef = doc(db, 'panels', docId, 'report_details', `${meta.docPrefix}__c${idx}`);
    return readSingleDocQuietly(chunkRef, forceServer);
  };

  let snaps = await Promise.all(
    Array.from({ length: meta.chunkCount }, (_, idx) => readChunk(idx, false))
  );

  // If any chunk is missing or has an outdated cached sig (e.g. same-day report re-uploaded),
  // force a fresh server read for the stale chunks.
  const staleIndices: number[] = [];
  for (let idx = 0; idx < snaps.length; idx++) {
    const snap = snaps[idx];
    if (!snap || !snap.exists()) {
      staleIndices.push(idx);
      continue;
    }
    const d = snap.data() as { data?: string; sig?: string };
    if (!d || typeof d.data !== 'string' || d.data === '-' || (meta.sig && d.sig && d.sig !== meta.sig)) {
      staleIndices.push(idx);
    }
  }
  if (staleIndices.length > 0 && !isFirestoreQuotaExceeded()) {
    const freshSnaps = await Promise.all(staleIndices.map((idx) => readChunk(idx, true)));
    snaps = [...snaps];
    staleIndices.forEach((chunkIdx, i) => {
      if (freshSnaps[i]) {
        snaps[chunkIdx] = freshSnaps[i];
      }
    });
  }

  const parts: string[] = [];
  for (const snap of snaps) {
    if (!snap || !snap.exists()) return null;
    const d = snap.data() as { data?: string; sig?: string };
    if (!d || typeof d.data !== 'string' || d.data === '-') return null;
    if (meta.sig && d.sig && d.sig !== meta.sig) return null;
    parts.push(d.data);
  }

  try {
    const jsonStr = await decompressBase64ToUtf8(parts.join(''), Boolean(meta.compressed));
    const parsed = JSON.parse(jsonStr) as {
      buckets?: GeneralStockCloudBucket[];
      pltIlpnPacked?: string;
    };
    if (!parsed || !Array.isArray(parsed.buckets)) return null;
    const result = {
      buckets: parsed.buckets,
      ...(typeof parsed.pltIlpnPacked === 'string' && parsed.pltIlpnPacked.trim() !== ''
        ? { pltIlpnPacked: parsed.pltIlpnPacked }
        : {}),
    };
    generalDetailSessionCache.set(cacheKey, result);
    return result;
  } catch (err) {
    console.warn('Falha ao descomprimir detalhamento do Estoque Geral:', err);
    return null;
  }
}

export async function publishGeneralStockToCloud(
  panelId: string,
  reports: GeneralStockFileRecord[],
  mapping: GeneralStockMappingConfig | null,
  ownerUid: string,
  _previousReportHashes?: Map<string, string>,
  previousMappingHash?: string,
  deletedIds?: string[]
): Promise<{ reportHashes: Map<string, string>; mappingHash: string }> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  const nextMappingHash = computeGeneralStockMappingHash(mapping);

  // 1. Save De/Para in 1 single packed doc (panels/depara_mapa) only if changed
  if (mapping && mapping.rules.length > 0 && previousMappingHash !== nextMappingHash) {
    await saveCloudDeParaMapping(mapping, safeOwnerUid);
  }

  // 2. Save ALL Estoque Geral consolidated KPI summaries (packed TSV) + detail chunks ONLY for last 2 dates via writeBatch
  const ordered = deduplicateGeneralStockFilesByReportDate(reports);
  const reportHashes = new Map<string, string>();
  const compactReports: CloudGeneralStockReportDoc[] = [];
  const detailOps: BatchWriteOp[] = [];
  const pendingDetailManifestUpdates: Array<{
    repId: string;
    meta: GeneralStockCloudDetailMeta;
    cacheEntry?: { buckets: GeneralStockCloudBucket[]; pltIlpnPacked?: string };
  }> = [];

  for (let idx = 0; idx < ordered.length; idx++) {
    const rep = ordered[idx]!;
    const repId = sanitizeFirestoreId(rep.id);
    const repHash = computeGeneralStockReportHash(rep, mapping);
    reportHashes.set(repId, repHash);

    const payloadData = buildGeneralStockCloudPayloadData(rep, mapping);
    const summaryBuckets = aggregateGeneralBucketsByDateAndCategory(payloadData.buckets);
    const compactDoc = compactGeneralStockReportForCloud(rep, mapping, safePanelId, safeOwnerUid);

    // Keep detailed PLT/ILPN chunks ONLY for the 2 most recent dates; older historical dates keep consolidated KPIs only
    const isRecentForFullDetail = idx >= ordered.length - 2;
    const hasRichLocalDetail = Boolean(
      (payloadData.pltIlpnPacked && payloadData.pltIlpnPacked.trim() !== '') ||
        payloadData.buckets.length > summaryBuckets.length
    );

    if (isRecentForFullDetail && hasRichLocalDetail) {
      const detailSig = `v2::${repHash}::b${payloadData.buckets.length}::p${payloadData.pltIlpnPacked?.length || 0}`;
      const prepared = await prepareGeneralReportDetailChunkOps(
        docId,
        repId,
        detailSig,
        payloadData.buckets,
        payloadData.pltIlpnPacked,
        rep.cloudDetailMeta
      );
      if (prepared.meta) {
        compactDoc.detailMeta = prepared.meta;
        if (prepared.ops.length > 0) {
          detailOps.push(...prepared.ops);
        }
        if (prepared.manifestEntry) {
          pendingDetailManifestUpdates.push({
            repId,
            meta: prepared.manifestEntry,
            cacheEntry: prepared.cacheEntry,
          });
        }
      } else if (rep.cloudDetailMeta) {
        compactDoc.detailMeta = rep.cloudDetailMeta;
      }
    } else if (isRecentForFullDetail && rep.cloudDetailMeta) {
      compactDoc.detailMeta = rep.cloudDetailMeta;
    }

    compactReports.push(compactDoc);
  }

  const activeIds = new Set(compactReports.map((c) => sanitizeFirestoreId(c.id)));
  const cleanDeletedIds = Array.isArray(deletedIds)
    ? Array.from(
        new Set(deletedIds.map((d) => sanitizeFirestoreId(d)).filter((d) => d && !activeIds.has(d)))
      ).slice(-100)
    : [];

  const publishPayloadSig = [
    GENERAL_STOCK_BUNDLE_FORMAT_VERSION,
    nextMappingHash,
    Array.from(reportHashes.values()).join('|'),
    cleanDeletedIds.join(','),
  ].join('::');

  if (lastPublishedTabPayloadSig.get(docId) === publishPayloadSig && detailOps.length === 0) {
    return {
      reportHashes,
      mappingHash: mapping ? nextMappingHash : '',
    };
  }

  const rawBundle: CloudTabGeneralStockBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'estoque_geral',
    ownerUid: safeOwnerUid,
    isPublished: true,
    formatVersion: GENERAL_STOCK_BUNDLE_FORMAT_VERSION,
    reports: compactReports,
    ...(cleanDeletedIds.length > 0 ? { deletedIds: cleanDeletedIds } : {}),
  };

  let { mainBundle, overflowChunks } = splitGeneralBundleWithOverflow(rawBundle, MAX_DOC_BYTES);

  const buildGeneralCommitOps = (
    targetMain: CloudTabGeneralStockBundleDoc,
    targetOverflow: CloudGeneralStockReportDoc[][]
  ): BatchWriteOp[] => {
    const ops: BatchWriteOp[] = [...detailOps];
    const nextOverflowSig = targetMain.overflowSig || '';
    const prevOverflowSig = getLastWrittenOverflowSig(docId);
    if (targetOverflow.length > 0 && (!nextOverflowSig || nextOverflowSig !== prevOverflowSig)) {
      targetOverflow.forEach((chunkReports, chunkIdx) => {
        ops.push({
          ref: doc(db, 'panels', docId, 'report_overflow', `c${chunkIdx}`),
          data: {
            i: chunkIdx,
            total: targetOverflow.length,
            reports: chunkReports,
          },
        });
      });
    }
    ops.push({
      ref: doc(db, 'panels', docId),
      data: targetMain as unknown as Record<string, unknown>,
    });
    ops.push(buildSyncMetadataOp('estoque_geral', publishPayloadSig));
    return ops;
  };

  let writeRes = await commitBatchWrites(buildGeneralCommitOps(mainBundle, overflowChunks));
  if (!writeRes.ok && writeRes.isSizeOrInvalidArg) {
    const fallback = splitGeneralBundleWithOverflow(rawBundle, FALLBACK_MAX_DOC_BYTES);
    mainBundle = fallback.mainBundle;
    overflowChunks = fallback.overflowChunks;
    writeRes = await commitBatchWrites(buildGeneralCommitOps(mainBundle, overflowChunks));
  }
  if (!writeRes.ok) {
    throw (
      writeRes.error ||
      new Error(
        writeRes.quotaExceeded
          ? 'resource-exhausted'
          : 'Falha ao publicar Estoque Geral na nuvem.'
      )
    );
  }

  if (pendingDetailManifestUpdates.length > 0) {
    const manifest =
      readLocalJson<Record<string, GeneralStockCloudDetailMeta>>(DETAIL_UPLOADED_MANIFEST_KEY) ||
      {};
    for (const u of pendingDetailManifestUpdates) {
      manifest[u.repId] = u.meta;
      if (u.cacheEntry) {
        generalDetailSessionCache.set(`${u.repId}::${u.meta.sig}`, u.cacheEntry);
      }
    }
    writeLocalJson(DETAIL_UPLOADED_MANIFEST_KEY, manifest);
  }

  setLastWrittenOverflowSig(docId, mainBundle.overflowSig || '');
  lastPublishedTabPayloadSig.set(docId, publishPayloadSig);

  const allOverflowReports = overflowChunks.flat();
  if (overflowChunks.length > 0 && mainBundle.overflowSig) {
    generalOverflowSessionCache.set(
      `${docId}::${overflowChunks.length}::${mainBundle.overflowSig}`,
      allOverflowReports
    );
  }
  writeLocalJson(cacheKey, mainBundle);
  sessionReadCache.set(docId, hydrateGeneralBundle(mainBundle, mapping, allOverflowReports));

  return {
    reportHashes,
    mappingHash: mapping ? nextMappingHash : '',
  };
}

export async function clearCloudGeneralStockReports(panelId: string): Promise<void> {
  const docId = getTabDocIdForGeneralStock(panelId);
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const cacheKey = `${LOCAL_CACHE_PREFIX}${docId}`;

  removeLocalJson(cacheKey);
  lastWrittenOverflowSigCache.delete(docId);
  lastPublishedTabPayloadSig.delete(docId);
  const clearedAtIso = new Date().toISOString();
  const emptyBundle: CloudTabGeneralStockBundleDoc = {
    id: docId,
    panelId: safePanelId,
    tab: 'estoque_geral',
    ownerUid: 'panel_admin',
    isPublished: true,
    formatVersion: GENERAL_STOCK_BUNDLE_FORMAT_VERSION,
    reports: [],
    overflowChunkCount: 0,
    overflowSig: '',
    clearedAtIso,
  };
  sessionReadCache.set(docId, hydrateGeneralBundle(emptyBundle, readCachedDeParaMapping()));

  const ref = doc(db, 'panels', docId);
  await writeSingleDocQuietly(
    ref,
    emptyBundle as unknown as Record<string, unknown>,
    'estoque_geral',
    `clear_${clearedAtIso}`
  );
}

// ============================================================================
// KARDEX DE ORIGEM C1- (1 único documento compacto em panels/c1_kardex)
// ============================================================================

export interface CloudC1KardexFileDoc {
  id: string;
  src: 'picking' | 'estoque_geral';
  d: string; // reportDateIso YYYY-MM-DD
  l: string; // reportDateLabel DD/MM/YYYY
  fn: string; // fileName
  u: string; // uploadedAtIso
  pltsP?: string; // Packed "PLT\tPOS_C1\n..."
  ilpnsP?: string; // Packed "ILPN\tPOS_C1[\tPLT]\n..."
}

export interface CloudC1KardexBundleDoc {
  id: string;
  panelId: string;
  ownerUid: string;
  isPublished: boolean;
  sig: string;
  files: CloudC1KardexFileDoc[];
}

function packC1PltMap(byPlt: Record<string, string>): string {
  const lines: string[] = [];
  for (const [rawPlt, rawPos] of Object.entries(byPlt)) {
    const plt = sanitizePackedToken(rawPlt, 64).toUpperCase();
    const pos = sanitizePackedToken(rawPos, 64);
    if (!plt || !pos || pos === '-') continue;
    lines.push(`${plt}\t${pos}`);
  }
  return lines.join('\n');
}

function unpackC1PltMap(packed?: string): Record<string, string> {
  const out: Record<string, string> = {};
  if (typeof packed !== 'string' || packed.trim() === '' || packed.trim() === '-') {
    return out;
  }
  const lines = packed.split('\n');
  for (const line of lines) {
    if (!line) continue;
    const tabIdx = line.indexOf('\t');
    if (tabIdx <= 0) continue;
    const plt = line.slice(0, tabIdx).trim().toUpperCase();
    const pos = line.slice(tabIdx + 1).trim();
    if (!plt || !pos) continue;
    out[plt] = pos;
  }
  return out;
}

function packC1IlpnMap(byIlpn: Record<string, SheetC1IlpnEntry>): string {
  const lines: string[] = [];
  for (const [rawIlpn, entry] of Object.entries(byIlpn)) {
    const ilpn = sanitizePackedToken(rawIlpn, 64).toUpperCase();
    const pos = sanitizePackedToken(entry?.p || '', 64);
    if (!ilpn || !pos || pos === '-') continue;
    const plt = entry?.plt ? sanitizePackedToken(entry.plt, 64).toUpperCase() : '';
    lines.push(plt && plt !== '-' ? `${ilpn}\t${pos}\t${plt}` : `${ilpn}\t${pos}`);
  }
  return lines.join('\n');
}

function unpackC1IlpnMap(packed?: string): Record<string, SheetC1IlpnEntry> {
  const out: Record<string, SheetC1IlpnEntry> = {};
  if (typeof packed !== 'string' || packed.trim() === '' || packed.trim() === '-') {
    return out;
  }
  const lines = packed.split('\n');
  for (const line of lines) {
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length < 2) continue;
    const ilpn = (parts[0] || '').trim().toUpperCase();
    const pos = (parts[1] || '').trim();
    const plt = (parts[2] || '').trim().toUpperCase();
    if (!ilpn || !pos) continue;
    out[ilpn] = plt && plt !== '-' ? { p: pos, plt } : { p: pos };
  }
  return out;
}

export function hydrateC1KardexBundle(
  bundle: CloudC1KardexBundleDoc | null
): C1KardexFileRecord[] {
  if (!bundle || !Array.isArray(bundle.files)) return [];
  const out: C1KardexFileRecord[] = [];
  for (const item of bundle.files) {
    if (!item || !item.id || !item.d) continue;
    const byPlt = unpackC1PltMap(item.pltsP);
    const byIlpn = unpackC1IlpnMap(item.ilpnsP);
    if (Object.keys(byPlt).length === 0 && Object.keys(byIlpn).length === 0) continue;
    out.push({
      id: item.id,
      source: item.src === 'picking' ? 'picking' : 'estoque_geral',
      reportDateIso: item.d,
      reportDateLabel: item.l || formatIsoDatePtBr(item.d) || item.d,
      fileName: item.fn || item.id,
      uploadedAtIso: item.u || '',
      byPlt,
      byIlpn,
    });
  }
  return out.sort((a, b) => {
    const d = b.reportDateIso.localeCompare(a.reportDateIso);
    if (d !== 0) return d;
    return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
  });
}

function extractActiveTransientKeysFromSnapshots(
  snapshots: SavedSnapshot[],
  onlyLatest = false
): { activeIlpns: Set<string>; activePlts: Set<string> } {
  const activeIlpns = new Set<string>();
  const activePlts = new Set<string>();
  const ordered = sortSnapshotsChronologically(
    deduplicateSnapshotsByReportDate(snapshots.filter((s) => s && !s.id.includes('-demo-')))
  );
  const targets =
    onlyLatest && ordered.length > 0 ? [ordered[ordered.length - 1]!] : ordered;

  for (const snap of targets) {
    const sheet = snap.workbook?.sheets[snap.selectedSheetIndex ?? 0] || snap.workbook?.sheets[0];
    if (!sheet) continue;
    const ext = extractTransientData(sheet, snap.criteria);
    for (const rec of ext.records) {
      if (isValidPltKey(rec.ilpn)) {
        activeIlpns.add(rec.ilpn.trim().toUpperCase());
      }
      if (isValidPltKey(rec.plt)) {
        activePlts.add(rec.plt.trim().toUpperCase());
      }
      if (rec.plts && typeof rec.plts === 'object') {
        for (const code of Object.keys(rec.plts)) {
          if (isValidPltKey(code)) {
            activePlts.add(code.trim().toUpperCase());
          }
        }
      }
    }
  }
  return { activeIlpns, activePlts };
}

function collectMergedC1KardexSources(
  c1KardexFiles: C1KardexFileRecord[],
  snapshots: SavedSnapshot[],
  generalStockFiles: GeneralStockFileRecord[]
): C1KardexFileRecord[] {
  const byId = new Map<string, C1KardexFileRecord>();
  const countEntries = (rec: C1KardexFileRecord) =>
    Object.keys(rec.byPlt || {}).length + Object.keys(rec.byIlpn || {}).length;

  const upsert = (rec: C1KardexFileRecord) => {
    if (!rec.id || !rec.reportDateIso) return;
    const nextCount = countEntries(rec);
    if (nextCount === 0) return;
    const prev = byId.get(rec.id);
    if (!prev || nextCount >= countEntries(prev)) {
      byId.set(rec.id, rec);
    }
  };

  for (const kf of c1KardexFiles) {
    if (kf) upsert(kf);
  }

  for (const ps of snapshots) {
    if (!ps || ps.id.includes('-demo-')) continue;
    const sh = ps.workbook?.sheets[ps.selectedSheetIndex ?? 0] || ps.workbook?.sheets[0];
    const idx =
      ps.c1HistoryIndex ||
      (sh && (sh.c1HistoryIndex || (sh.rows && sh.rows.length > 0))
        ? extractC1HistoryIndexFromSheet(sh)
        : undefined);
    if (!idx) continue;
    const reportDateIso = getSnapshotReportDateKey(ps);
    upsert({
      id: `picking__${reportDateIso}`,
      source: 'picking',
      reportDateIso,
      reportDateLabel: formatIsoDatePtBr(reportDateIso) || reportDateIso,
      fileName: ps.workbook?.fileName || ps.label || `picking__${reportDateIso}`,
      uploadedAtIso: ps.extractedAtIso || '',
      byPlt: idx.byPlt,
      byIlpn: idx.byIlpn,
    });
  }

  for (const gr of generalStockFiles) {
    if (!gr || gr.id.includes('-demo-')) continue;
    const sh = gr.workbook?.sheets[gr.selectedSheetIndex ?? 0] || gr.workbook?.sheets[0];
    const idx =
      gr.c1HistoryIndex ||
      (sh && (sh.c1HistoryIndex || (sh.rows && sh.rows.length > 0))
        ? extractC1HistoryIndexFromSheet(sh)
        : undefined);
    if (!idx) continue;
    const reportDateIso = getGeneralStockReportDateKey(gr);
    upsert({
      id: `estoque_geral__${reportDateIso}`,
      source: 'estoque_geral',
      reportDateIso,
      reportDateLabel: formatIsoDatePtBr(reportDateIso) || reportDateIso,
      fileName: gr.workbook?.fileName || gr.label || `estoque_geral__${reportDateIso}`,
      uploadedAtIso: gr.uploadedAtIso || '',
      byPlt: idx.byPlt,
      byIlpn: idx.byIlpn,
    });
  }

  return Array.from(byId.values()).sort((a, b) => {
    const d = b.reportDateIso.localeCompare(a.reportDateIso);
    if (d !== 0) return d;
    return (b.uploadedAtIso || '').localeCompare(a.uploadedAtIso || '');
  });
}

function filterKardexFilesForActiveKeys(
  sources: C1KardexFileRecord[],
  activeIlpns: Set<string>,
  activePlts: Set<string>,
  dedupeSamePos = false
): CloudC1KardexFileDoc[] {
  const expandedPlts = new Set<string>(activePlts);

  // Also include any PLT referenced by an active ILPN's historical C1- record
  for (const src of sources) {
    for (const [rawIlpn, entry] of Object.entries(src.byIlpn || {})) {
      const normIlpn = rawIlpn.trim().toUpperCase();
      if (!activeIlpns.has(normIlpn)) continue;
      if (entry?.plt && isValidPltKey(entry.plt)) {
        expandedPlts.add(entry.plt.trim().toUpperCase());
      }
    }
  }

  const lastIlpnSig = new Map<string, string>();
  const lastPltPos = new Map<string, string>();
  const docs: CloudC1KardexFileDoc[] = [];

  for (const src of sources) {
    const matchedPlts: Record<string, string> = {};
    const matchedIlpns: Record<string, SheetC1IlpnEntry> = {};

    for (const [rawPlt, rawPos] of Object.entries(src.byPlt || {})) {
      const normPlt = rawPlt.trim().toUpperCase();
      if (!expandedPlts.has(normPlt) || !rawPos) continue;
      const pos = rawPos.trim();
      if (dedupeSamePos && lastPltPos.get(normPlt) === pos) continue;
      matchedPlts[normPlt] = pos;
      if (dedupeSamePos) lastPltPos.set(normPlt, pos);
    }

    for (const [rawIlpn, entry] of Object.entries(src.byIlpn || {})) {
      const normIlpn = rawIlpn.trim().toUpperCase();
      if (!activeIlpns.has(normIlpn) || !entry?.p) continue;
      const pos = entry.p.trim();
      const plt = entry.plt ? entry.plt.trim().toUpperCase() : '';
      const sig = `${pos}|${plt}`;
      if (dedupeSamePos && lastIlpnSig.get(normIlpn) === sig) continue;
      matchedIlpns[normIlpn] = plt ? { p: pos, plt } : { p: pos };
      if (dedupeSamePos) lastIlpnSig.set(normIlpn, sig);
    }

    const pltsP = packC1PltMap(matchedPlts);
    const ilpnsP = packC1IlpnMap(matchedIlpns);
    if (!pltsP && !ilpnsP) continue;

    const fileDoc: CloudC1KardexFileDoc = {
      id: sanitizeFirestoreId(src.id),
      src: src.source,
      d: nonEmptyTrimmed(src.reportDateIso, getTodayIsoDate(), 20),
      l: nonEmptyTrimmed(src.reportDateLabel, src.reportDateIso, 20),
      fn: nonEmptyTrimmed(src.fileName, src.id, 180),
      u: nonEmptyTrimmed(src.uploadedAtIso, new Date().toISOString(), 50),
    };
    if (pltsP) fileDoc.pltsP = pltsP;
    if (ilpnsP) fileDoc.ilpnsP = ilpnsP;
    docs.push(fileDoc);
  }

  return docs;
}

export function computeC1KardexSyncSignature(
  snapshots: SavedSnapshot[],
  c1KardexFiles: C1KardexFileRecord[]
): string {
  const ordered = sortSnapshotsChronologically(
    deduplicateSnapshotsByReportDate(snapshots.filter((s) => s && !s.id.includes('-demo-')))
  );
  const latest = ordered[ordered.length - 1];
  const snapPart = latest
    ? `${sanitizeFirestoreId(latest.id)}:${getSnapshotReportDateKey(latest)}:${latest.workbook?.fileName || ''}:${latest.workbook?.fileSize || 0}:${latest.extractedAtIso || ''}`
    : 'none';
  const kardexPart = c1KardexFiles
    .map((f) => `${f.id}:${f.reportDateIso}:${f.uploadedAtIso || ''}`)
    .sort()
    .join('|');
  return `c1_kardex_v2::${snapPart}::${kardexPart}`;
}

export interface CloudC1KardexLoadResult {
  exists: boolean;
  sig: string;
  files: C1KardexFileRecord[];
}

export function readCachedCloudC1Kardex(): CloudC1KardexLoadResult {
  const cached = readLocalJson<CloudC1KardexBundleDoc>(C1_KARDEX_LOCAL_CACHE_KEY);
  if (!cached) return { exists: false, sig: '', files: [] };
  return {
    exists: true,
    sig: cached.sig || '',
    files: hydrateC1KardexBundle(cached),
  };
}

export async function loadCloudC1Kardex(
  forceServer = false
): Promise<CloudC1KardexLoadResult> {
  if (!forceServer && sessionReadCache.has(C1_KARDEX_DOC_ID)) {
    return sessionReadCache.get(C1_KARDEX_DOC_ID) as CloudC1KardexLoadResult;
  }

  const ref = doc(db, 'panels', C1_KARDEX_DOC_ID);
  const snap = await readSingleDocQuietly(ref, forceServer);

  if (snap && snap.exists()) {
    const raw = snap.data() as CloudC1KardexBundleDoc;
    writeLocalJson(C1_KARDEX_LOCAL_CACHE_KEY, raw);
    const hydrated: CloudC1KardexLoadResult = {
      exists: true,
      sig: raw.sig || '',
      files: hydrateC1KardexBundle(raw),
    };
    sessionReadCache.set(C1_KARDEX_DOC_ID, hydrated);
    return hydrated;
  }

  if (!forceServer) {
    const localCached = readLocalJson<CloudC1KardexBundleDoc>(C1_KARDEX_LOCAL_CACHE_KEY);
    if (localCached) {
      const hydrated: CloudC1KardexLoadResult = {
        exists: true,
        sig: localCached.sig || '',
        files: hydrateC1KardexBundle(localCached),
      };
      sessionReadCache.set(C1_KARDEX_DOC_ID, hydrated);
      return hydrated;
    }
  }

  const empty: CloudC1KardexLoadResult = { exists: false, sig: '', files: [] };
  sessionReadCache.set(C1_KARDEX_DOC_ID, empty);
  return empty;
}

export async function publishC1KardexToCloud(
  panelId: string,
  snapshots: SavedSnapshot[],
  c1KardexFiles: C1KardexFileRecord[],
  generalStockFiles: GeneralStockFileRecord[],
  ownerUid: string
): Promise<{ ok: boolean; filesCount: number; sig: string }> {
  const safePanelId = sanitizeFirestoreId(panelId).slice(0, 64);
  const safeOwnerUid = sanitizeFirestoreId(ownerUid || 'panel_admin');
  const mergedSources = collectMergedC1KardexSources(
    c1KardexFiles,
    snapshots,
    generalStockFiles
  );
  const sig = computeC1KardexSyncSignature(snapshots, c1KardexFiles);

  if (mergedSources.length === 0) {
    return { ok: true, filesCount: 0, sig };
  }

  if (lastPublishedTabPayloadSig.get(C1_KARDEX_DOC_ID) === sig) {
    return { ok: true, filesCount: mergedSources.length, sig };
  }

  const C1_LEAN_MAX_BYTES = 420_000;

  const buildCandidate = (limitBytes: number): CloudC1KardexBundleDoc => {
    // Focus strictly on active keys present in the latest PICKING snapshot and deduplicate unchanged positions
    // across historical dates to keep Firestore document writes minimal.
    const latestKeys = extractActiveTransientKeysFromSnapshots(snapshots, true);
    if (latestKeys.activeIlpns.size === 0 && latestKeys.activePlts.size === 0) {
      return {
        id: C1_KARDEX_DOC_ID,
        panelId: safePanelId,
        ownerUid: safeOwnerUid,
        isPublished: true,
        sig,
        files: [],
      };
    }

    const dedupedFiles = filterKardexFilesForActiveKeys(
      mergedSources,
      latestKeys.activeIlpns,
      latestKeys.activePlts,
      true
    );
    const baseBundle: CloudC1KardexBundleDoc = {
      id: C1_KARDEX_DOC_ID,
      panelId: safePanelId,
      ownerUid: safeOwnerUid,
      isPublished: true,
      sig,
      files: dedupedFiles,
    };
    if (fitsWithinByteLimit(baseBundle, limitBytes)) return baseBundle;

    // Trim oldest excess files until safely under byte limit
    const trimmed = [...dedupedFiles];
    while (trimmed.length > 1) {
      const candidate: CloudC1KardexBundleDoc = { ...baseBundle, files: trimmed };
      if (fitsWithinByteLimit(candidate, limitBytes)) return candidate;
      trimmed.pop(); // sources are sorted desc, so pop drops the oldest date
    }
    return { ...baseBundle, files: trimmed };
  };

  let bundle = buildCandidate(C1_LEAN_MAX_BYTES);
  const ref = doc(db, 'panels', C1_KARDEX_DOC_ID);
  let writeRes = await writeSingleDocWithStatus(
    ref,
    bundle as unknown as Record<string, unknown>,
    'c1_kardex',
    sig
  );
  if (!writeRes.ok && writeRes.isSizeOrInvalidArg) {
    bundle = buildCandidate(280_000);
    writeRes = await writeSingleDocWithStatus(
      ref,
      bundle as unknown as Record<string, unknown>,
      'c1_kardex',
      sig
    );
  }
  if (!writeRes.ok && !writeRes.quotaExceeded) {
    throw writeRes.error || new Error('Falha ao publicar histórico C1- na nuvem.');
  }

  if (writeRes.ok) {
    lastPublishedTabPayloadSig.set(C1_KARDEX_DOC_ID, sig);
  }
  writeLocalJson(C1_KARDEX_LOCAL_CACHE_KEY, bundle);
  sessionReadCache.set(C1_KARDEX_DOC_ID, {
    exists: true,
    sig,
    files: hydrateC1KardexBundle(bundle),
  });

  return { ok: true, filesCount: bundle.files.length, sig };
}

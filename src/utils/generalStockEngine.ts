import {
  GENERAL_STOCK_CATEGORIES,
  type GeneralStockCategory,
  type GeneralStockCategorySummary,
  type GeneralStockCloudBucket,
  type GeneralStockCloudSampleRow,
  type GeneralStockFileRecord,
  type GeneralStockMappingConfig,
  type GeneralStockMappingRule,
  type GeneralStockMonthOption,
  type GeneralStockReportAnalytics,
  type GeneralStockRowRecord,
  type GeneralStockUnmappedSummary,
  type ParsedCell,
  type ParsedSheetData,
  type ParsedWorkbookData,
} from '../types/warehouse';
import {
  classifyTransientPosition,
  colLetterToIndex,
  extractDateParts,
  parseFlexibleDate,
  parseFlexibleNumber,
} from './excelParser';
import {
  detectIsoDateFromFilename,
  formatIsoDatePtBr,
  getOngoingDayCutoffIso,
  getTodayIsoDate,
  sortGeneralStockFilesChronologically,
} from './snapshotStorage';
import {
  classifyCalendarDateTier,
  type ActiveTimeAlertTier,
  type TimeAlertTier,
} from './timeAlertTiers';
import type {
  GeneralStockDeadlineTierCategoryItem,
  GeneralStockDeadlineTierPositionItem,
  GeneralStockDeadlineTierStats,
  GeneralStockDeadlineTiers,
} from '../types/warehouse';

const MONTH_SHORT_PT: Record<number, string> = {
  0: 'Jan',
  1: 'Fev',
  2: 'Mar',
  3: 'Abr',
  4: 'Mai',
  5: 'Jun',
  6: 'Jul',
  7: 'Ago',
  8: 'Set',
  9: 'Out',
  10: 'Nov',
  11: 'Dez',
};

export const GENERAL_STOCK_CATEGORY_COLORS: Record<GeneralStockCategory, string> = {
  Avaria: '#EF4444',
  CQ: '#FBBF24',
  Devolução: '#A78BFA',
  Importado: '#818CF8',
  Pendencias: '#FB7185',
  Picking: '#22B8CF',
  'Posição de estoque': '#3B82F6',
  'Pré Sorter': '#EC4899',
  Recebimento: '#34D399',
  Reintegração: '#38BDF8',
  'Sem endereço': '#F97316',
  'Sem utilização': '#94A3B8',
  Subida: '#F59E0B',
};

export const CRITICAL_GENERAL_CATEGORIES = new Set<GeneralStockCategory>([
  'Avaria',
  'Pendencias',
  'Sem endereço',
  'Sem utilização',
  'CQ',
  'Devolução',
]);

export function normalizePlainText(raw: unknown): string {
  return String(raw ?? '')
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

export function normalizeCompactKey(raw: unknown): string {
  return normalizePlainText(raw).replace(/[^A-Z0-9]/g, '');
}

const CATEGORY_LOOKUP = new Map<string, GeneralStockCategory>([
  ['AVARIA', 'Avaria'],
  ['AVARIAS', 'Avaria'],
  ['CQ', 'CQ'],
  ['CONTROLE DE QUALIDADE', 'CQ'],
  ['DEVOLUCAO', 'Devolução'],
  ['DEVOLUCOES', 'Devolução'],
  ['IMPORTADO', 'Importado'],
  ['IMPORTADOS', 'Importado'],
  ['PENDENCIA', 'Pendencias'],
  ['PENDENCIAS', 'Pendencias'],
  ['PICKING', 'Picking'],
  ['POSICAO DE ESTOQUE', 'Posição de estoque'],
  ['POSICAO ESTOQUE', 'Posição de estoque'],
  ['POSICOES DE ESTOQUE', 'Posição de estoque'],
  ['PRE SORTER', 'Pré Sorter'],
  ['PRE-SORTER', 'Pré Sorter'],
  ['PRESORTER', 'Pré Sorter'],
  ['RECEBIMENTO', 'Recebimento'],
  ['REINTEGRACAO', 'Reintegração'],
  ['REINTEGRACOES', 'Reintegração'],
  ['SEM ENDERECO', 'Sem endereço'],
  ['SEM UTILIZACAO', 'Sem utilização'],
  ['SUBIDA', 'Picking'],
]);

export function isForcedPickingPosition(rawPosition: unknown): boolean {
  return classifyTransientPosition(rawPosition) !== null;
}

export function resolveEffectiveGeneralStockCategory(
  rawPosition: unknown,
  candidateCategory: GeneralStockCategory | null
): GeneralStockCategory | null {
  if (isForcedPickingPosition(rawPosition)) {
    return 'Picking';
  }
  if (candidateCategory === 'Subida') {
    return 'Picking';
  }
  return candidateCategory;
}

export function normalizeCategoryName(raw: unknown): GeneralStockCategory | null {
  const plain = normalizePlainText(raw);
  if (!plain) return null;
  const direct = CATEGORY_LOOKUP.get(plain);
  if (direct) return direct;

  // Compact fallback (e.g. SEMENDERECO, POSICAODEESTOQUE)
  const compact = plain.replace(/[^A-Z0-9]/g, '');
  for (const [key, cat] of CATEGORY_LOOKUP.entries()) {
    if (key.replace(/[^A-Z0-9]/g, '') === compact) {
      return cat;
    }
  }
  return null;
}

function getCellText(cell: ParsedCell | undefined): string {
  if (!cell) return '';
  const formatted = (cell.formatted ?? '').replace(/\u00A0/g, ' ').trim();
  if (formatted !== '') return formatted;
  if (cell.raw !== null && cell.raw !== undefined) {
    return String(cell.raw).replace(/\u00A0/g, ' ').trim();
  }
  return '';
}

function getCellNumeric(cell: ParsedCell | undefined): number {
  if (!cell) return 0;
  if (typeof cell.raw === 'number' && Number.isFinite(cell.raw)) {
    return cell.raw;
  }
  const formatted = (cell.formatted ?? '').replace(/\u00A0/g, ' ').trim();
  if (formatted !== '') {
    return parseFlexibleNumber(formatted, true);
  }
  if (cell.raw !== null && cell.raw !== undefined) {
    return parseFlexibleNumber(cell.raw, true);
  }
  return 0;
}

function isEnderecosSheetName(name: string): boolean {
  const norm = normalizePlainText(name);
  return norm === 'ENDERECOS' || norm === 'ENDERECO' || norm.includes('ENDERECOS');
}

function countMappingPairsInSheet(sheet: ParsedSheetData): number {
  if (!sheet || sheet.rows.length === 0) return 0;
  let count = 0;
  const limit = Math.min(sheet.rows.length, 20000);
  for (let r = 0; r < limit; r++) {
    const row = sheet.rows[r];
    if (!row) continue;
    const bText = getCellText(row[1]);
    const eCat = normalizeCategoryName(getCellText(row[4]));
    if (bText && eCat) count++;
  }
  return count;
}

export function detectGeneralStockFileKind(
  wb: ParsedWorkbookData
): 'mapping' | 'report' {
  const normName = normalizePlainText(wb.fileName);
  const looksLikeReportName =
    normName.includes('RELATORIO DE ESTOQUE') ||
    normName.includes('ESTOQUE CDA') ||
    (normName.includes('RELATORIO') && normName.includes('CDA'));

  if (looksLikeReportName) {
    return 'report';
  }

  const looksLikeMappingName =
    normName.includes('POSICOES TRANSITORIAS') ||
    normName.includes('POSICAO TRANSITORIA') ||
    normName.includes('DE PARA') ||
    normName.includes('DEPARA') ||
    (normName.includes('GESTAO') && normName.includes('TRANSITORIA'));

  const hasEnderecosSheetWithPairs = wb.sheets.some(
    (s) => isEnderecosSheetName(s.name) && countMappingPairsInSheet(s) > 0
  );

  if (looksLikeMappingName || hasEnderecosSheetWithPairs) {
    return 'mapping';
  }

  let bestMappingCount = 0;
  for (const sheet of wb.sheets) {
    const c = countMappingPairsInSheet(sheet);
    if (c > bestMappingCount) bestMappingCount = c;
  }

  if (bestMappingCount >= 2) {
    return 'mapping';
  }

  return 'report';
}

export function extractMappingFromWorkbook(
  wb: ParsedWorkbookData,
  preferredSheetIdx?: number
): GeneralStockMappingConfig {
  if (wb.sheets.length === 0) {
    throw new Error(`O arquivo "${wb.fileName}" não possui guias legíveis.`);
  }

  let sheetIdx =
    preferredSheetIdx !== undefined && wb.sheets[preferredSheetIdx]
      ? preferredSheetIdx
      : -1;

  if (sheetIdx < 0) {
    // 1. Prioriza explicitamente a aba "ENDEREÇOS" (Gestão - Posições Transitórias)
    const exactEnderecosIdx = wb.sheets.findIndex(
      (s) => normalizePlainText(s.name) === 'ENDERECOS' && countMappingPairsInSheet(s) > 0
    );
    if (exactEnderecosIdx >= 0) {
      sheetIdx = exactEnderecosIdx;
    } else {
      const partialEnderecosIdx = wb.sheets.findIndex(
        (s) => isEnderecosSheetName(s.name) && countMappingPairsInSheet(s) > 0
      );
      if (partialEnderecosIdx >= 0) {
        sheetIdx = partialEnderecosIdx;
      }
    }
  }

  if (sheetIdx < 0) {
    sheetIdx = 0;
    let bestCount = -1;
    for (let i = 0; i < wb.sheets.length; i++) {
      const candidateSheet = wb.sheets[i];
      if (!candidateSheet) continue;
      const c = countMappingPairsInSheet(candidateSheet);
      if (c > bestCount) {
        bestCount = c;
        sheetIdx = i;
      }
    }
  }

  const sheet = wb.sheets[sheetIdx];
  if (!sheet || sheet.rows.length === 0) {
    throw new Error(`A planilha "${wb.fileName}" está vazia.`);
  }

  // Row 0 is header unless Row 0 already has a valid canonical category in Coluna E
  const row0Cat = normalizeCategoryName(getCellText(sheet.rows[0]?.[4]));
  const startRow = row0Cat ? 0 : 1;

  const ruleMap = new Map<string, GeneralStockMappingRule>();
  let ignoredRowsCount = 0;

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row) continue;

    const variation = getCellText(row[1]); // Coluna B
    const rawCategory = getCellText(row[4]); // Coluna E
    if (!variation && !rawCategory) continue;

    const normalizedCategory = normalizeCategoryName(rawCategory);
    const category = resolveEffectiveGeneralStockCategory(variation, normalizedCategory);
    if (!variation || !category) {
      ignoredRowsCount++;
      continue;
    }

    const normalizedKey = normalizePlainText(variation);
    const compactKey = normalizeCompactKey(variation);
    if (!normalizedKey) {
      ignoredRowsCount++;
      continue;
    }

    ruleMap.set(normalizedKey, {
      variation,
      normalizedKey,
      compactKey,
      category,
      rawCategory,
    });
  }

  const rules = Array.from(ruleMap.values());
  if (rules.length === 0) {
    throw new Error(
      `Nenhum vínculo válido entre Coluna B (variações) e Coluna E (posições principais) foi encontrado na aba "${sheet.name}" de "${wb.fileName}". Verifique a aba ENDEREÇOS.`
    );
  }

  return {
    id: `map-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    fileName: wb.fileName,
    sheetName: sheet.name,
    uploadedAtIso: new Date().toISOString(),
    rules,
    ignoredRowsCount,
  };
}

export interface CompiledMappingLookup {
  exactMap: Map<string, GeneralStockMappingRule>;
  compactMap: Map<string, GeneralStockMappingRule>;
  wildcardRules: { prefix: string; rule: GeneralStockMappingRule }[];
}

export function compileMappingLookup(
  mapping: GeneralStockMappingConfig | null
): CompiledMappingLookup {
  const exactMap = new Map<string, GeneralStockMappingRule>();
  const compactMap = new Map<string, GeneralStockMappingRule>();
  const wildcardRules: { prefix: string; rule: GeneralStockMappingRule }[] = [];

  if (!mapping || !Array.isArray(mapping.rules)) {
    return { exactMap, compactMap, wildcardRules };
  }

  for (const rawRule of mapping.rules) {
    if (!rawRule || typeof rawRule.normalizedKey !== 'string' || !rawRule.normalizedKey) continue;
    const effectiveCategory =
      resolveEffectiveGeneralStockCategory(rawRule.variation, rawRule.category) || rawRule.category;
    const rule: GeneralStockMappingRule =
      effectiveCategory === rawRule.category
        ? rawRule
        : { ...rawRule, category: effectiveCategory };
    if (!exactMap.has(rule.normalizedKey)) {
      exactMap.set(rule.normalizedKey, rule);
    }
    if (rule.compactKey && !compactMap.has(rule.compactKey)) {
      compactMap.set(rule.compactKey, rule);
    }
    if (rule.normalizedKey.includes('*')) {
      const prefix = rule.normalizedKey.replace(/\*+$/, '').trim();
      if (prefix) {
        wildcardRules.push({ prefix, rule });
      }
    }
  }

  wildcardRules.sort((a, b) => b.prefix.length - a.prefix.length);
  return { exactMap, compactMap, wildcardRules };
}

const EMPTY_POSITION_TOKENS = new Set([
  'VAZIO',
  '(VAZIO)',
  'SEM ENDERECO',
  'SEM POSICAO',
  '-',
  '--',
  'N/A',
  'NA',
  'NULL',
]);

export function resolvePositionWithMapping(
  rawPosition: string,
  lookup: CompiledMappingLookup,
  emptyAsSemEndereco = true
): { category: GeneralStockCategory | null; matchedRuleVariation: string | null } {
  const norm = normalizePlainText(rawPosition);
  if (!norm) {
    if (emptyAsSemEndereco) {
      return {
        category: 'Sem endereço',
        matchedRuleVariation: 'Coluna C vazia → Sem endereço',
      };
    }
    return { category: null, matchedRuleVariation: null };
  }

  const exact = lookup.exactMap.get(norm);

  // Regra explícita: RUA (início RUA), SUBIDA e PICSHORT contabilizam todos na posição Picking
  if (isForcedPickingPosition(rawPosition)) {
    return {
      category: 'Picking',
      matchedRuleVariation: exact?.variation || 'RUA / SUBIDA / PICSHORT → Picking',
    };
  }

  // Regra explícita: qualquer variação da Coluna C que comece com "CQ" contabiliza na posição CQ
  if (norm.startsWith('CQ')) {
    return {
      category: 'CQ',
      matchedRuleVariation: exact?.variation || 'Início CQ → CQ',
    };
  }

  if (exact) {
    return {
      category: resolveEffectiveGeneralStockCategory(rawPosition, exact.category),
      matchedRuleVariation: exact.variation,
    };
  }

  const compact = normalizeCompactKey(rawPosition);
  if (compact) {
    const compactMatch = lookup.compactMap.get(compact);
    if (compactMatch) {
      return {
        category: resolveEffectiveGeneralStockCategory(rawPosition, compactMatch.category),
        matchedRuleVariation: compactMatch.variation,
      };
    }
  }

  for (const w of lookup.wildcardRules) {
    if (norm.startsWith(w.prefix)) {
      return {
        category: resolveEffectiveGeneralStockCategory(rawPosition, w.rule.category),
        matchedRuleVariation: w.rule.variation,
      };
    }
  }

  // Fallback: if Coluna C already matches one of the canonical position names
  const directCat = resolveEffectiveGeneralStockCategory(
    rawPosition,
    normalizeCategoryName(rawPosition)
  );
  if (directCat) {
    return { category: directCat, matchedRuleVariation: directCat };
  }

  if (emptyAsSemEndereco && EMPTY_POSITION_TOKENS.has(norm)) {
    return {
      category: 'Sem endereço',
      matchedRuleVariation: `${rawPosition.trim()} → Sem endereço`,
    };
  }

  return { category: null, matchedRuleVariation: null };
}

function findReportHeaderRowIndex(sheet: ParsedSheetData): number | null {
  const maxScan = Math.min(sheet.rows.length, 6);
  const headerHints = [
    'POS',
    'LOCAL',
    'ENDERECO',
    'QTD',
    'QUANT',
    'SALDO',
    'ESTOQUE',
    'DIF',
    'ON HAND',
    'ALLOCATED',
    'ALOCAVEL',
    'FASE',
  ];

  for (let r = 0; r < maxScan; r++) {
    const row = sheet.rows[r];
    if (!row) continue;
    const lCell = row[11];
    const mCell = row[12];
    const cText = normalizePlainText(getCellText(row[2]));
    const lText = getCellText(lCell);
    const mText = getCellText(mCell);

    const lNum = lText ? parseFlexibleNumber(lCell?.raw ?? lText, false) : NaN;
    const mNum = mText ? parseFlexibleNumber(mCell?.raw ?? mText, false) : NaN;

    if ((lText && Number.isNaN(lNum)) || (mText && Number.isNaN(mNum))) {
      return r;
    }

    if (headerHints.some((h) => cText.includes(h))) {
      return r;
    }
  }

  return sheet.hasDetectedHeader && sheet.rows.length >= 2 ? 0 : null;
}

function isLikelyCalendarDateCell(cell: ParsedCell | undefined): boolean {
  if (!cell) return false;
  const txt = getCellText(cell);
  if (!txt) return false;
  // Never treat plain decimal/integer quantity cells without date formatting as dates
  if (typeof cell.raw === 'number' && !cell.numFmt && !/[/.-]/.test(txt)) {
    return false;
  }
  const parsed = parseFlexibleDate(cell);
  if (!parsed.isCalendarDate) return false;
  return parsed.key >= '2015-01-01' && parsed.key <= '2035-12-31';
}

function detectReportDateColIndex(
  sheet: ParsedSheetData,
  hasHeader: boolean
): number | null {
  const startRow = hasHeader ? 1 : 0;
  const sampleEnd = Math.min(sheet.rows.length, startRow + 40);
  if (sampleEnd <= startRow) return null;

  // 1. Prefer column whose header explicitly indicates a date (avoiding Cols C, L, M, N)
  if (hasHeader && sheet.rows[0]) {
    for (let c = 0; c < sheet.colCount; c++) {
      if (c === 2 || c === 11 || c === 12 || c === 13) continue;
      const hdr = normalizePlainText(getCellText(sheet.rows[0][c]));
      if (
        hdr &&
        (hdr === 'DATA' ||
          hdr.startsWith('DATA ') ||
          hdr.startsWith('DT ') ||
          hdr.includes('EMISSAO') ||
          hdr.includes('ATUALIZ') ||
          hdr.includes('DATE'))
      ) {
        let validDates = 0;
        let nonEmpty = 0;
        for (let r = startRow; r < sampleEnd; r++) {
          const cell = sheet.rows[r]?.[c];
          if (getCellText(cell)) {
            nonEmpty++;
            if (isLikelyCalendarDateCell(cell)) validDates++;
          }
        }
        if (nonEmpty > 0 && validDates / nonEmpty >= 0.4) return c;
      }
    }
  }

  // 2. Check Coluna S (index 18) if populated with calendar dates
  if (sheet.colCount > 18) {
    let validDates = 0;
    let nonEmpty = 0;
    for (let r = startRow; r < sampleEnd; r++) {
      const cell = sheet.rows[r]?.[18];
      if (getCellText(cell)) {
        nonEmpty++;
        if (isLikelyCalendarDateCell(cell)) validDates++;
      }
    }
    if (nonEmpty > 0 && validDates / nonEmpty >= 0.5) return 18;
  }

  return null;
}

function cleanHeaderTitle(rawHeader: string, fallback: string): string {
  const trimmed = (rawHeader || '').trim();
  if (!trimmed || /^Coluna\s+[A-Z]+$/i.test(trimmed)) return fallback;
  return trimmed;
}

function formatMonthLabelPt(monthKey: string): string {
  const m = monthKey.match(/^(\d{4})-(\d{2})$/);
  if (!m) return monthKey;
  const idx = Number(m[2]) - 1;
  return `${MONTH_SHORT_PT[idx] || m[2]}/${m[1]}`;
}

export function getReportDefaultIsoDate(report: GeneralStockFileRecord): string {
  return (
    report.detectedDate ||
    detectIsoDateFromFilename(report.workbook?.fileName || '') ||
    (report.uploadedAtIso ? report.uploadedAtIso.slice(0, 10) : '') ||
    getTodayIsoDate()
  );
}

export function findBestGeneralStockReportSheetIndex(
  sheets: ParsedSheetData[]
): number {
  if (sheets.length === 0) return 0;
  let bestIdx = 0;
  let bestScore = -1;

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    if (!s || s.rowCount === 0) continue;
    const hasCols = s.colCount >= 13 ? 100000 : 0;
    const score = hasCols + s.rowCount;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

interface DeadlineTierBucketAccumulator {
  totalL: number;
  totalM: number;
  rowCount: number;
  categories: Map<GeneralStockCategory, { totalL: number; totalM: number; rowCount: number }>;
  positions: Map<
    string,
    { rawPosition: string; category: GeneralStockCategory; totalL: number; totalM: number; rowCount: number }
  >;
}

interface DeadlineTiersAccumulator {
  decision48h: DeadlineTierBucketAccumulator;
  critical7d: DeadlineTierBucketAccumulator;
  adjustableOver7d: DeadlineTierBucketAccumulator;
}

function createDeadlineTierBucketAccumulator(): DeadlineTierBucketAccumulator {
  return {
    totalL: 0,
    totalM: 0,
    rowCount: 0,
    categories: new Map(),
    positions: new Map(),
  };
}

function createDeadlineTiersAccumulator(): DeadlineTiersAccumulator {
  return {
    decision48h: createDeadlineTierBucketAccumulator(),
    critical7d: createDeadlineTierBucketAccumulator(),
    adjustableOver7d: createDeadlineTierBucketAccumulator(),
  };
}

function recordDeadlineTierEntry(
  acc: DeadlineTiersAccumulator,
  tier: TimeAlertTier,
  category: GeneralStockCategory,
  rawPosition: string,
  qtyL: number,
  qtyM: number,
  rowCount: number
): void {
  if (tier === 'undated') return;
  // Posição de estoque não é posição transitória — não entra nos alertas de prazo
  if (category === 'Posição de estoque') return;
  const qtyAlocavel = qtyL - qtyM;
  if (qtyAlocavel < 0) return;

  const target =
    tier === 'decision_48h'
      ? acc.decision48h
      : tier === 'critical_7d'
        ? acc.critical7d
        : acc.adjustableOver7d;

  target.totalL += qtyL;
  target.totalM += qtyM;
  target.rowCount += rowCount;

  const catEntry = target.categories.get(category) || { totalL: 0, totalM: 0, rowCount: 0 };
  catEntry.totalL += qtyL;
  catEntry.totalM += qtyM;
  catEntry.rowCount += rowCount;
  target.categories.set(category, catEntry);

  const cleanPos = (rawPosition || '').trim() || category;
  const posKey = `${category}__${cleanPos}`;
  const posEntry = target.positions.get(posKey) || {
    rawPosition: cleanPos,
    category,
    totalL: 0,
    totalM: 0,
    rowCount: 0,
  };
  posEntry.totalL += qtyL;
  posEntry.totalM += qtyM;
  posEntry.rowCount += rowCount;
  target.positions.set(posKey, posEntry);
}

function emptyGeneralStockDeadlineTiers(): GeneralStockDeadlineTiers {
  return {
    decision48h: { totalL: 0, totalM: 0, diff: 0, rowCount: 0, shareL: 0, categories: [], positions: [] },
    critical7d: { totalL: 0, totalM: 0, diff: 0, rowCount: 0, shareL: 0, categories: [], positions: [] },
    adjustableOver7d: { totalL: 0, totalM: 0, diff: 0, rowCount: 0, shareL: 0, categories: [], positions: [] },
  };
}

function finalizeGeneralStockDeadlineTiers(
  acc: DeadlineTiersAccumulator
): GeneralStockDeadlineTiers {
  const diff48h = Math.max(0, acc.decision48h.totalL - acc.decision48h.totalM);
  const diff7d = Math.max(0, acc.critical7d.totalL - acc.critical7d.totalM);
  const diffOver7d = Math.max(0, acc.adjustableOver7d.totalL - acc.adjustableOver7d.totalM);
  const totalPosDiff = diff48h + diff7d + diffOver7d;

  const assignStats = (b: DeadlineTierBucketAccumulator): GeneralStockDeadlineTierStats => {
    const bucketDiff = Math.max(0, b.totalL - b.totalM);
    const categories: GeneralStockDeadlineTierCategoryItem[] = Array.from(b.categories.entries())
      .map(([category, v]) => {
        const vDiff = v.totalL - v.totalM;
        return {
          category,
          color: GENERAL_STOCK_CATEGORY_COLORS[category],
          totalL: v.totalL,
          totalM: v.totalM,
          diff: vDiff,
          rowCount: v.rowCount,
          shareL: bucketDiff > 0 && vDiff > 0 ? (vDiff / bucketDiff) * 100 : 0,
        };
      })
      .sort((x, y) => y.diff - x.diff || y.totalL - x.totalL);

    const positions: GeneralStockDeadlineTierPositionItem[] = Array.from(b.positions.values())
      .map((v) => {
        const vDiff = v.totalL - v.totalM;
        return {
          rawPosition: v.rawPosition,
          category: v.category,
          color: GENERAL_STOCK_CATEGORY_COLORS[v.category],
          totalL: v.totalL,
          totalM: v.totalM,
          diff: vDiff,
          rowCount: v.rowCount,
          shareL: bucketDiff > 0 && vDiff > 0 ? (vDiff / bucketDiff) * 100 : 0,
        };
      })
      .sort((x, y) => y.diff - x.diff || y.totalL - x.totalL);

    return {
      totalL: b.totalL,
      totalM: b.totalM,
      diff: bucketDiff,
      rowCount: b.rowCount,
      shareL: totalPosDiff > 0 && bucketDiff > 0 ? (bucketDiff / totalPosDiff) * 100 : 0,
      categories,
      positions,
    };
  };

  return {
    decision48h: assignStats(acc.decision48h),
    critical7d: assignStats(acc.critical7d),
    adjustableOver7d: assignStats(acc.adjustableOver7d),
  };
}

export interface GeneralStockAnalyticsOptions {
  selectedMonthKeys?: string[];
  selectedDateKeys?: string[];
  selectedCategory?: string;
  alertFilter?: 'ALL' | 'WITH_DIFF' | 'CRITICAL' | 'ZERO_DIFF';
  tierFilter?: 'ALL' | ActiveTimeAlertTier;
  referenceMs?: number;
  includeOngoingDay?: boolean;
}

export function extractGeneralStockReportAnalytics(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  options?: GeneralStockAnalyticsOptions
): GeneralStockReportAnalytics {
  return extractGeneralStockReportCore(report, mapping, options).analytics;
}

function extractGeneralStockReportCore(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  options?: GeneralStockAnalyticsOptions
): {
  analytics: GeneralStockReportAnalytics;
  unmappedRawRows: GeneralStockRowRecord[];
} {
  if (report.isCloudCompact && report.cloudBuckets) {
    return {
      analytics: extractAnalyticsFromCloudBuckets(report, mapping, options),
      unmappedRawRows: [],
    };
  }

  const sheet =
    report.workbook.sheets[report.selectedSheetIndex] || report.workbook.sheets[0];

  if (!sheet || sheet.rows.length === 0) {
    return {
      analytics: {
      headers: {
        pos: 'Posição (Col. C)',
        colL: 'Coluna L',
        colM: 'Coluna M',
        colN: 'Diferença (L − M)',
      },
      totals: {
        totalL: 0,
        totalM: 0,
        diff: 0,
        mappedRows: 0,
        unmappedRows: 0,
        unmappedTotalL: 0,
        unmappedTotalM: 0,
        unmappedDiff: 0,
        divergenceCategoriesCount: 0,
        criticalCategoriesCount: 0,
      },
      categories: GENERAL_STOCK_CATEGORIES.map((cat) => ({
        category: cat,
        color: GENERAL_STOCK_CATEGORY_COLORS[cat],
        rowCount: 0,
        totalL: 0,
        totalM: 0,
        diff: 0,
        shareL: 0,
        hasDivergence: false,
        isCriticalCategory: CRITICAL_GENERAL_CATEGORIES.has(cat),
        alertLevel: 'ok',
        variations: [],
        rows: [],
      })),
      unmapped: [],
      availableMonths: [],
      availableDays: [],
      hasInSheetDates: false,
      deadlineTiers: emptyGeneralStockDeadlineTiers(),
    },
    unmappedRawRows: [],
  };
  }

  const headerRowIdx = findReportHeaderRowIndex(sheet);
  const hasHeader = headerRowIdx !== null;
  const startRow = headerRowIdx !== null ? headerRowIdx + 1 : 0;
  const posIdx = colLetterToIndex('C');
  const colLIdx = colLetterToIndex('L');
  const colMIdx = colLetterToIndex('M');
  const colNIdx = colLetterToIndex('N');

  const headerRow = headerRowIdx !== null ? sheet.rows[headerRowIdx] : undefined;
  const headers = {
    pos: cleanHeaderTitle(getCellText(headerRow?.[posIdx]), 'Posição (Col. C)'),
    colL: cleanHeaderTitle(getCellText(headerRow?.[colLIdx]), 'Coluna L'),
    colM: cleanHeaderTitle(getCellText(headerRow?.[colMIdx]), 'Coluna M'),
    colN: cleanHeaderTitle(getCellText(headerRow?.[colNIdx]), 'Diferença (L − M)'),
  };

  const dateColIdx = detectReportDateColIndex(sheet, hasHeader);
  const fallbackIso = getReportDefaultIsoDate(report);
  const fallbackLabel = formatIsoDatePtBr(fallbackIso);
  const fallbackMonthKey = fallbackIso.slice(0, 7);
  const fallbackMonthLabel = formatMonthLabelPt(fallbackMonthKey);

  const compiledLookup = compileMappingLookup(mapping);

  const monthMap = new Map<string, GeneralStockMonthOption>();
  const dayMap = new Map<
    string,
    { key: string; label: string; sortValue: number; isCalendarDate: boolean }
  >();

  const selectedMonths = new Set(options?.selectedMonthKeys || []);
  const selectedDays = new Set(options?.selectedDateKeys || []);

  // Find last non-empty row index so unlabeled total detection only applies at the bottom of the sheet
  let lastNonEmptyRowIdx = sheet.rows.length - 1;
  while (
    lastNonEmptyRowIdx >= startRow &&
    (!(sheet.rows[lastNonEmptyRowIdx]) ||
      sheet.rows[lastNonEmptyRowIdx]!.every((c) => (c?.formatted ?? '').trim() === ''))
  ) {
    lastNonEmptyRowIdx--;
  }

  const allRawRows: GeneralStockRowRecord[] = [];
  const inSheetCalendarDates = new Set<string>();
  let hasInSheetDates = false;
  let runningTotalL = 0;
  let runningTotalM = 0;
  let runningDataRows = 0;

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;

    const rawPos = getCellText(row[posIdx]);
    const qtyL = getCellNumeric(row[colLIdx]);
    const qtyM = getCellNumeric(row[colMIdx]);
    const qtyNCell = getCellNumeric(row[colNIdx]);
    const diff = qtyL - qtyM;

    if (!rawPos && qtyL === 0 && qtyM === 0 && qtyNCell === 0) continue;
    if (qtyL < 0 || qtyM < 0 || diff < 0) continue;

    const normPos = normalizePlainText(rawPos);

    // Protect against Excel Total/Subtotal summary footer rows (especially when Coluna C is empty)
    if (normPos === 'TOTAL' || normPos === 'TOTAL GERAL' || normPos === 'SUBTOTAL') {
      continue;
    }

    if (!normPos) {
      let hasTotalLabelBeforePos = false;
      let hasAnyDescriptiveBeforeQty = false;
      const checkLimit = Math.min(row.length, colLIdx);
      for (let c = 0; c < checkLimit; c++) {
        if (c === posIdx) continue;
        const txt = normalizePlainText(getCellText(row[c]));
        if (!txt) continue;
        hasAnyDescriptiveBeforeQty = true;
        if (
          txt === 'TOTAL' ||
          txt === 'TOTAL GERAL' ||
          txt === 'SUBTOTAL' ||
          txt === 'SUB TOTAL' ||
          txt.startsWith('TOTAL ') ||
          txt.startsWith('TOTAL:') ||
          txt.startsWith('SUBTOTAL ')
        ) {
          hasTotalLabelBeforePos = true;
          break;
        }
      }
      if (hasTotalLabelBeforePos) {
        continue;
      }
      // Unlabeled grand-total row at the very bottom of the table: A..K all empty and both L and M equal sum of prior rows
      if (
        r === lastNonEmptyRowIdx &&
        !hasAnyDescriptiveBeforeQty &&
        runningDataRows >= 2 &&
        Math.abs(runningTotalL) > 0.001 &&
        Math.abs(qtyL - runningTotalL) < 0.01 &&
        Math.abs(qtyM - runningTotalM) < 0.01
      ) {
        continue;
      }
    }

    const { category, matchedRuleVariation } = resolvePositionWithMapping(
      rawPos,
      compiledLookup,
      true
    );

    runningTotalL += qtyL;
    runningTotalM += qtyM;
    runningDataRows++;

    let dateKey = fallbackIso;
    let dateLabel = fallbackLabel;
    let isCalendarDate = /^\d{4}-\d{2}-\d{2}$/.test(fallbackIso);

    if (dateColIdx !== null) {
      const parsedDate = parseFlexibleDate(row[dateColIdx]);
      if (parsedDate.isCalendarDate) {
        hasInSheetDates = true;
        inSheetCalendarDates.add(parsedDate.key);
        dateKey = parsedDate.key;
        dateLabel = parsedDate.label;
        isCalendarDate = true;
      }
    }

    const parts = extractDateParts(dateKey, dateLabel);
    const monthKey =
      parts.year && parts.month ? `${parts.year}-${parts.month}` : fallbackMonthKey;
    const monthLabel =
      parts.year && parts.month ? formatMonthLabelPt(monthKey) : fallbackMonthLabel;

    allRawRows.push({
      rowNumber: r + 1,
      rawPosition: rawPos || '(Coluna C vazia)',
      category,
      matchedRuleVariation,
      qtyL,
      qtyM,
      diff,
      dateKey,
      dateLabel,
      monthKey,
      monthLabel,
      isCalendarDate,
    });
  }

  // Exclude ongoing-day rows when the spreadsheet contains an explicit date column
  const ongoingCutoffIso =
    !options?.includeOngoingDay && hasInSheetDates && inSheetCalendarDates.size > 0
      ? getOngoingDayCutoffIso(report.uploadedAtIso, inSheetCalendarDates)
      : null;

  const visibleRows = ongoingCutoffIso
    ? allRawRows.filter((row) => !row.isCalendarDate || row.dateKey < ongoingCutoffIso)
    : allRawRows;

  for (const row of visibleRows) {
    if (!monthMap.has(row.monthKey)) {
      monthMap.set(row.monthKey, {
        key: row.monthKey,
        label: row.monthLabel,
        sortValue: Number(row.monthKey.replace('-', '')) || 0,
      });
    }
    if (!dayMap.has(row.dateKey)) {
      const sortValue = row.isCalendarDate
        ? Number(row.dateKey.replace(/-/g, '')) || 0
        : 0;
      dayMap.set(row.dateKey, {
        key: row.dateKey,
        label: row.dateLabel,
        sortValue,
        isCalendarDate: row.isCalendarDate,
      });
    }
  }

  // Apply month & date filters to rows
  const filteredRows = visibleRows.filter((row) => {
    if (selectedMonths.size > 0 && !selectedMonths.has(row.monthKey)) return false;
    if (selectedDays.size > 0 && !selectedDays.has(row.dateKey)) return false;
    return true;
  });

  // Aggregate by the 12 canonical categories
  const catBuckets = new Map<
    GeneralStockCategory,
    {
      rowCount: number;
      totalL: number;
      totalM: number;
      diff: number;
      variations: Map<string, { rowCount: number; totalL: number; totalM: number; diff: number }>;
      rows: GeneralStockRowRecord[];
    }
  >();

  for (const cat of GENERAL_STOCK_CATEGORIES) {
    catBuckets.set(cat, {
      rowCount: 0,
      totalL: 0,
      totalM: 0,
      diff: 0,
      variations: new Map(),
      rows: [],
    });
  }

  const unmappedMap = new Map<string, GeneralStockUnmappedSummary>();
  const unmappedRawRows: GeneralStockRowRecord[] = [];
  let totalL = 0;
  let totalM = 0;
  let mappedRows = 0;
  let unmappedRows = 0;
  let unmappedTotalL = 0;
  let unmappedTotalM = 0;

  const refMs = options?.referenceMs ?? Date.now();
  const tierFilter = options?.tierFilter ?? 'ALL';
  const rawDeadlineTiers = createDeadlineTiersAccumulator();

  for (const row of filteredRows) {
    if (!row.category) {
      unmappedRawRows.push(row);
      unmappedRows++;
      unmappedTotalL += row.qtyL;
      unmappedTotalM += row.qtyM;
      const existing = unmappedMap.get(row.rawPosition) || {
        rawPosition: row.rawPosition,
        rowCount: 0,
        totalL: 0,
        totalM: 0,
        diff: 0,
      };
      existing.rowCount += 1;
      existing.totalL += row.qtyL;
      existing.totalM += row.qtyM;
      existing.diff = existing.totalL - existing.totalM;
      unmappedMap.set(row.rawPosition, existing);
      continue;
    }

    if (
      options?.selectedCategory &&
      options.selectedCategory !== 'ALL' &&
      row.category !== options.selectedCategory
    ) {
      continue;
    }

    const rowTier = classifyCalendarDateTier(row.dateKey, row.isCalendarDate, refMs);
    recordDeadlineTierEntry(
      rawDeadlineTiers,
      rowTier,
      row.category,
      row.rawPosition,
      row.qtyL,
      row.qtyM,
      1
    );

    if (
      tierFilter !== 'ALL' &&
      (row.category === 'Posição de estoque' || rowTier !== tierFilter || row.diff < 0)
    ) {
      continue;
    }

    mappedRows++;
    totalL += row.qtyL;
    totalM += row.qtyM;

    const bucket = catBuckets.get(row.category)!;
    bucket.rowCount += 1;
    bucket.totalL += row.qtyL;
    bucket.totalM += row.qtyM;
    bucket.diff = bucket.totalL - bucket.totalM;
    bucket.rows.push(row);

    const varBucket = bucket.variations.get(row.rawPosition) || {
      rowCount: 0,
      totalL: 0,
      totalM: 0,
      diff: 0,
    };
    varBucket.rowCount += 1;
    varBucket.totalL += row.qtyL;
    varBucket.totalM += row.qtyM;
    varBucket.diff = varBucket.totalL - varBucket.totalM;
    bucket.variations.set(row.rawPosition, varBucket);
  }

  const totalAbsL = Array.from(catBuckets.values()).reduce(
    (acc, b) => acc + Math.max(0, b.totalL),
    0
  );

  let divergenceCategoriesCount = 0;
  let criticalCategoriesCount = 0;

  let categories: GeneralStockCategorySummary[] = GENERAL_STOCK_CATEGORIES.map((cat) => {
    const b = catBuckets.get(cat)!;
    const hasDivergence = Math.abs(b.diff) > 0.0001;
    const isCriticalCategory = CRITICAL_GENERAL_CATEGORIES.has(cat);
    const hasVolume = Math.abs(b.totalL) > 0.0001 || Math.abs(b.totalM) > 0.0001;

    if (hasDivergence) divergenceCategoriesCount++;
    if (isCriticalCategory && hasVolume) criticalCategoriesCount++;

    const alertLevel: GeneralStockCategorySummary['alertLevel'] = hasDivergence
      ? 'divergence'
      : isCriticalCategory && hasVolume
        ? 'attention'
        : 'ok';

    const variations = Array.from(b.variations.entries())
      .map(([rawPosition, v]) => ({
        rawPosition,
        rowCount: v.rowCount,
        totalL: v.totalL,
        totalM: v.totalM,
        diff: v.diff,
      }))
      .sort((a, bVar) => Math.abs(bVar.totalL) - Math.abs(a.totalL));

    return {
      category: cat,
      color: GENERAL_STOCK_CATEGORY_COLORS[cat],
      rowCount: b.rowCount,
      totalL: b.totalL,
      totalM: b.totalM,
      diff: b.diff,
      shareL: totalAbsL > 0 && b.totalL > 0 ? (b.totalL / totalAbsL) * 100 : 0,
      hasDivergence,
      isCriticalCategory,
      alertLevel,
      variations,
      rows: b.rows,
    };
  });

  if (options?.selectedCategory && options.selectedCategory !== 'ALL') {
    categories = categories.filter((c) => c.category === options.selectedCategory);
  }

  if (options?.alertFilter === 'WITH_DIFF') {
    categories = categories.filter((c) => c.hasDivergence);
  } else if (options?.alertFilter === 'CRITICAL') {
    categories = categories.filter(
      (c) => c.alertLevel === 'divergence' || c.alertLevel === 'attention'
    );
  } else if (options?.alertFilter === 'ZERO_DIFF') {
    categories = categories.filter((c) => !c.hasDivergence && c.rowCount > 0);
  }

  // Preserve exact alphabetical FASE order matching GENERAL_STOCK_CATEGORIES
  // (Avaria, CQ, Devolução, Importado, Pendencias, Picking, Posição de estoque, Pré Sorter, Recebimento, Reintegração, Sem endereço, Sem utilização, Subida)

  const unmapped = Array.from(unmappedMap.values()).sort(
    (a, b) => Math.abs(b.totalL) - Math.abs(a.totalL)
  );

  const availableMonths = Array.from(monthMap.values()).sort(
    (a, b) => a.sortValue - b.sortValue
  );
  const availableDays = Array.from(dayMap.values()).sort((a, b) => {
    if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
    return a.label.localeCompare(b.label, 'pt-BR');
  });

  return {
    analytics: {
      headers,
      totals: {
        totalL,
        totalM,
        diff: totalL - totalM,
        mappedRows,
        unmappedRows,
        unmappedTotalL,
        unmappedTotalM,
        unmappedDiff: unmappedTotalL - unmappedTotalM,
        divergenceCategoriesCount,
        criticalCategoriesCount,
      },
      categories,
      unmapped,
      availableMonths,
      availableDays,
      hasInSheetDates,
      deadlineTiers: finalizeGeneralStockDeadlineTiers(rawDeadlineTiers),
    },
    unmappedRawRows,
  };
}

function extractAnalyticsFromCloudBuckets(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null,
  options?: GeneralStockAnalyticsOptions
): GeneralStockReportAnalytics {
  const headers = report.cloudHeaders || {
    pos: 'Posição',
    colL: 'Coluna L',
    colM: 'Coluna M',
    colN: 'Diferença',
  };
  const buckets = report.cloudBuckets || [];
  const sampleRows = report.cloudSampleRows || [];
  const compiledLookup = compileMappingLookup(mapping);

  const monthMap = new Map<string, GeneralStockMonthOption>();
  const dayMap = new Map<
    string,
    { key: string; label: string; sortValue: number; isCalendarDate: boolean }
  >();

  const selectedMonths = new Set(options?.selectedMonthKeys || []);
  const selectedDays = new Set(options?.selectedDateKeys || []);

  const catBuckets = new Map<
    GeneralStockCategory,
    {
      rowCount: number;
      totalL: number;
      totalM: number;
      diff: number;
      variations: Map<string, { rowCount: number; totalL: number; totalM: number; diff: number }>;
      rows: GeneralStockRowRecord[];
    }
  >();

  for (const cat of GENERAL_STOCK_CATEGORIES) {
    catBuckets.set(cat, {
      rowCount: 0,
      totalL: 0,
      totalM: 0,
      diff: 0,
      variations: new Map(),
      rows: [],
    });
  }

  const unmappedMap = new Map<string, GeneralStockUnmappedSummary>();
  let totalL = 0;
  let totalM = 0;
  let mappedRows = 0;
  let unmappedRows = 0;
  let unmappedTotalL = 0;
  let unmappedTotalM = 0;
  const distinctDates = new Set<string>();
  const calendarDates = new Set<string>();
  for (const b of buckets) {
    distinctDates.add(b.d);
    if (b.cd && /^\d{4}-\d{2}-\d{2}$/.test(b.d)) {
      calendarDates.add(b.d);
    }
  }
  const hasInSheetDatesCloud = distinctDates.size > 1;
  const ongoingCutoffIso =
    !options?.includeOngoingDay && hasInSheetDatesCloud && calendarDates.size > 0
      ? getOngoingDayCutoffIso(report.uploadedAtIso, calendarDates)
      : null;

  const cloudRefMs = options?.referenceMs ?? Date.now();
  const cloudTierFilter = options?.tierFilter ?? 'ALL';
  const cloudRawDeadlineTiers = createDeadlineTiersAccumulator();

  for (const b of buckets) {
    if (b.ql < 0 || b.qm < 0 || b.ql - b.qm < 0) continue;
    if (ongoingCutoffIso && b.cd && b.d >= ongoingCutoffIso) continue;
    const parts = extractDateParts(b.d, b.l);
    const monthKey =
      parts.year && parts.month ? `${parts.year}-${parts.month}` : b.d.slice(0, 7);
    const monthLabel =
      parts.year && parts.month ? formatMonthLabelPt(monthKey) : b.l;

    if (!monthMap.has(monthKey)) {
      monthMap.set(monthKey, {
        key: monthKey,
        label: monthLabel,
        sortValue: Number(monthKey.replace('-', '')) || 0,
      });
    }
    if (!dayMap.has(b.d)) {
      dayMap.set(b.d, {
        key: b.d,
        label: b.l,
        sortValue: b.s,
        isCalendarDate: b.cd,
      });
    }

    if (selectedMonths.size > 0 && !selectedMonths.has(monthKey)) continue;
    if (selectedDays.size > 0 && !selectedDays.has(b.d)) continue;

    const rawForLookup = b.p === '(Coluna C vazia)' ? '' : b.p;
    const resolvedFromMapping = mapping
      ? resolvePositionWithMapping(rawForLookup, compiledLookup, true).category
      : null;
    const category = resolveEffectiveGeneralStockCategory(
      rawForLookup,
      resolvedFromMapping || normalizeCategoryName(b.c)
    );

    if (!category) {
      unmappedRows += b.n;
      unmappedTotalL += b.ql;
      unmappedTotalM += b.qm;
      const existing = unmappedMap.get(b.p) || {
        rawPosition: b.p,
        rowCount: 0,
        totalL: 0,
        totalM: 0,
        diff: 0,
      };
      existing.rowCount += b.n;
      existing.totalL += b.ql;
      existing.totalM += b.qm;
      existing.diff = existing.totalL - existing.totalM;
      unmappedMap.set(b.p, existing);
      continue;
    }

    if (
      options?.selectedCategory &&
      options.selectedCategory !== 'ALL' &&
      category !== options.selectedCategory
    ) {
      continue;
    }

    const bucketTier = classifyCalendarDateTier(b.d, b.cd, cloudRefMs);
    recordDeadlineTierEntry(
      cloudRawDeadlineTiers,
      bucketTier,
      category,
      b.p,
      b.ql,
      b.qm,
      b.n
    );

    if (
      cloudTierFilter !== 'ALL' &&
      (category === 'Posição de estoque' || bucketTier !== cloudTierFilter || b.ql - b.qm < 0)
    ) {
      continue;
    }

    mappedRows += b.n;
    totalL += b.ql;
    totalM += b.qm;

    const cb = catBuckets.get(category)!;
    cb.rowCount += b.n;
    cb.totalL += b.ql;
    cb.totalM += b.qm;
    cb.diff = cb.totalL - cb.totalM;

    const varBucket = cb.variations.get(b.p) || {
      rowCount: 0,
      totalL: 0,
      totalM: 0,
      diff: 0,
    };
    varBucket.rowCount += b.n;
    varBucket.totalL += b.ql;
    varBucket.totalM += b.qm;
    varBucket.diff = varBucket.totalL - varBucket.totalM;
    cb.variations.set(b.p, varBucket);
  }

  for (const sr of sampleRows) {
    if (sr.ql < 0 || sr.qm < 0 || sr.ql - sr.qm < 0) continue;
    if (ongoingCutoffIso && /^\d{4}-\d{2}-\d{2}$/.test(sr.d) && sr.d >= ongoingCutoffIso) {
      continue;
    }
    const parts = extractDateParts(sr.d, sr.dl);
    const monthKey =
      parts.year && parts.month ? `${parts.year}-${parts.month}` : sr.d.slice(0, 7);
    const monthLabel =
      parts.year && parts.month ? formatMonthLabelPt(monthKey) : sr.dl;

    if (selectedMonths.size > 0 && !selectedMonths.has(monthKey)) continue;
    if (selectedDays.size > 0 && !selectedDays.has(sr.d)) continue;

    const srIsCal = /^\d{4}-\d{2}-\d{2}$/.test(sr.d);
    if (cloudTierFilter !== 'ALL') {
      const srTier = classifyCalendarDateTier(sr.d, srIsCal, cloudRefMs);
      if (srTier !== cloudTierFilter) continue;
    }

    const rawForLookup = sr.p === '(Coluna C vazia)' ? '' : sr.p;
    const resolved = mapping
      ? resolvePositionWithMapping(rawForLookup, compiledLookup, true)
      : {
          category: resolveEffectiveGeneralStockCategory(
            rawForLookup,
            normalizeCategoryName(sr.c)
          ),
          matchedRuleVariation: isForcedPickingPosition(rawForLookup)
            ? 'RUA / SUBIDA / PICSHORT → Picking'
            : null,
        };
    const category = resolveEffectiveGeneralStockCategory(
      rawForLookup,
      resolved.category || normalizeCategoryName(sr.c)
    );
    if (!category) continue;
    if (cloudTierFilter !== 'ALL' && category === 'Posição de estoque') continue;

    if (
      options?.selectedCategory &&
      options.selectedCategory !== 'ALL' &&
      category !== options.selectedCategory
    ) {
      continue;
    }

    const cb = catBuckets.get(category)!;
    cb.rows.push({
      rowNumber: sr.r,
      rawPosition: sr.p,
      category,
      matchedRuleVariation: resolved.matchedRuleVariation,
      qtyL: sr.ql,
      qtyM: sr.qm,
      diff: sr.ql - sr.qm,
      dateKey: sr.d,
      dateLabel: sr.dl,
      monthKey,
      monthLabel,
      isCalendarDate: srIsCal,
    });
  }

  const totalAbsL = Array.from(catBuckets.values()).reduce(
    (acc, b) => acc + Math.max(0, b.totalL),
    0
  );

  let divergenceCategoriesCount = 0;
  let criticalCategoriesCount = 0;

  let categories: GeneralStockCategorySummary[] = GENERAL_STOCK_CATEGORIES.map((cat) => {
    const b = catBuckets.get(cat)!;
    const hasDivergence = Math.abs(b.diff) > 0.0001;
    const isCriticalCategory = CRITICAL_GENERAL_CATEGORIES.has(cat);
    const hasVolume = Math.abs(b.totalL) > 0.0001 || Math.abs(b.totalM) > 0.0001;

    if (hasDivergence) divergenceCategoriesCount++;
    if (isCriticalCategory && hasVolume) criticalCategoriesCount++;

    const alertLevel: GeneralStockCategorySummary['alertLevel'] = hasDivergence
      ? 'divergence'
      : isCriticalCategory && hasVolume
        ? 'attention'
        : 'ok';

    const variations = Array.from(b.variations.entries())
      .map(([rawPosition, v]) => ({
        rawPosition,
        rowCount: v.rowCount,
        totalL: v.totalL,
        totalM: v.totalM,
        diff: v.diff,
      }))
      .sort((a, bVar) => Math.abs(bVar.totalL) - Math.abs(a.totalL));

    return {
      category: cat,
      color: GENERAL_STOCK_CATEGORY_COLORS[cat],
      rowCount: b.rowCount,
      totalL: b.totalL,
      totalM: b.totalM,
      diff: b.diff,
      shareL: totalAbsL > 0 && b.totalL > 0 ? (b.totalL / totalAbsL) * 100 : 0,
      hasDivergence,
      isCriticalCategory,
      alertLevel,
      variations,
      rows: b.rows,
    };
  });

  if (options?.selectedCategory && options.selectedCategory !== 'ALL') {
    categories = categories.filter((c) => c.category === options.selectedCategory);
  }

  if (options?.alertFilter === 'WITH_DIFF') {
    categories = categories.filter((c) => c.hasDivergence);
  } else if (options?.alertFilter === 'CRITICAL') {
    categories = categories.filter(
      (c) => c.alertLevel === 'divergence' || c.alertLevel === 'attention'
    );
  } else if (options?.alertFilter === 'ZERO_DIFF') {
    categories = categories.filter((c) => !c.hasDivergence && c.rowCount > 0);
  }

  const unmapped = Array.from(unmappedMap.values()).sort(
    (a, b) => Math.abs(b.totalL) - Math.abs(a.totalL)
  );

  const availableMonths = Array.from(monthMap.values()).sort(
    (a, b) => a.sortValue - b.sortValue
  );
  const availableDays = Array.from(dayMap.values()).sort((a, b) => {
    if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
    return a.label.localeCompare(b.label, 'pt-BR');
  });

  return {
    headers,
    totals: {
      totalL,
      totalM,
      diff: totalL - totalM,
      mappedRows,
      unmappedRows,
      unmappedTotalL,
      unmappedTotalM,
      unmappedDiff: unmappedTotalL - unmappedTotalM,
      divergenceCategoriesCount,
      criticalCategoriesCount,
    },
    categories,
    unmapped,
    availableMonths,
    availableDays,
    hasInSheetDates: hasInSheetDatesCloud,
    deadlineTiers: finalizeGeneralStockDeadlineTiers(cloudRawDeadlineTiers),
  };
}

export interface GeneralStockHistoryPhaseDelta {
  category: GeneralStockCategory;
  color: string;
  prevL: number;
  currL: number;
  deltaL: number;
  prevDiff: number;
  currDiff: number;
  deltaDiff: number;
}

export interface GeneralStockDailyHistoryRow {
  report: GeneralStockFileRecord;
  dateKey: string;
  dateLabel: string;
  totalL: number;
  totalM: number;
  diff: number;
  prevTotalL: number | null;
  prevTotalM: number | null;
  prevDiff: number | null;
  deltaL: number | null;
  deltaM: number | null;
  deltaDiff: number | null;
  unmappedRows: number;
  phaseDeltas: GeneralStockHistoryPhaseDelta[];
}

export interface GeneralStockCompareVariationRow {
  rawPosition: string;
  beforeL: number;
  beforeM: number;
  beforeDiff: number;
  afterL: number;
  afterM: number;
  afterDiff: number;
  deltaL: number;
  deltaM: number;
  deltaDiff: number;
}

export interface GeneralStockCompareCategoryRow {
  category: GeneralStockCategory;
  color: string;
  beforeL: number;
  beforeM: number;
  beforeDiff: number;
  afterL: number;
  afterM: number;
  afterDiff: number;
  deltaL: number;
  deltaM: number;
  deltaDiff: number;
  variations: GeneralStockCompareVariationRow[];
}

export interface GeneralStockComparisonResult {
  beforeDateLabel: string;
  afterDateLabel: string;
  headers: {
    pos: string;
    colL: string;
    colM: string;
    colN: string;
  };
  totals: {
    beforeL: number;
    beforeM: number;
    beforeDiff: number;
    afterL: number;
    afterM: number;
    afterDiff: number;
    deltaL: number;
    deltaM: number;
    deltaDiff: number;
  };
  categories: GeneralStockCompareCategoryRow[];
}

function getEffectiveAnalyticsIsoDate(
  report: GeneralStockFileRecord,
  analytics: GeneralStockReportAnalytics
): string {
  if (analytics.hasInSheetDates) {
    const completedDays = analytics.availableDays.filter((d) => d.isCalendarDate);
    const last = completedDays[completedDays.length - 1];
    if (last) return last.key;
  }
  return getReportDefaultIsoDate(report);
}

export function computeGeneralStockHistory(
  reports: GeneralStockFileRecord[],
  mapping: GeneralStockMappingConfig | null
): {
  rows: GeneralStockDailyHistoryRow[];
  periodSummary: {
    firstDateLabel: string;
    lastDateLabel: string;
    firstL: number;
    lastL: number;
    netDeltaL: number;
    firstDiff: number;
    lastDiff: number;
    netDeltaDiff: number;
  } | null;
} {
  if (reports.length === 0) return { rows: [], periodSummary: null };
  const ordered = sortGeneralStockFilesChronologically(reports);
  const rows: GeneralStockDailyHistoryRow[] = [];
  let prevAnalytics: GeneralStockReportAnalytics | null = null;

  for (const rep of ordered) {
    const an = extractGeneralStockReportAnalytics(rep, mapping);
    const iso = getEffectiveAnalyticsIsoDate(rep, an);
    const dateLabel = formatIsoDatePtBr(iso);

    const prevCatMap = new Map(
      (prevAnalytics?.categories || []).map((c) => [c.category, c])
    );

    const phaseDeltas: GeneralStockHistoryPhaseDelta[] = an.categories.map((cat) => {
      const prev = prevCatMap.get(cat.category);
      const prevL = prev?.totalL ?? 0;
      const prevDiff = prev?.diff ?? 0;
      return {
        category: cat.category,
        color: cat.color,
        prevL,
        currL: cat.totalL,
        deltaL: cat.totalL - prevL,
        prevDiff,
        currDiff: cat.diff,
        deltaDiff: cat.diff - prevDiff,
      };
    });

    rows.push({
      report: rep,
      dateKey: iso,
      dateLabel,
      totalL: an.totals.totalL,
      totalM: an.totals.totalM,
      diff: an.totals.diff,
      prevTotalL: prevAnalytics ? prevAnalytics.totals.totalL : null,
      prevTotalM: prevAnalytics ? prevAnalytics.totals.totalM : null,
      prevDiff: prevAnalytics ? prevAnalytics.totals.diff : null,
      deltaL: prevAnalytics ? an.totals.totalL - prevAnalytics.totals.totalL : null,
      deltaM: prevAnalytics ? an.totals.totalM - prevAnalytics.totals.totalM : null,
      deltaDiff: prevAnalytics ? an.totals.diff - prevAnalytics.totals.diff : null,
      unmappedRows: an.totals.unmappedRows,
      phaseDeltas,
    });

    prevAnalytics = an;
  }

  const first = rows[0];
  const last = rows[rows.length - 1];
  const periodSummary =
    rows.length >= 2 && first && last
      ? {
          firstDateLabel: first.dateLabel,
          lastDateLabel: last.dateLabel,
          firstL: first.totalL,
          lastL: last.totalL,
          netDeltaL: last.totalL - first.totalL,
          firstDiff: first.diff,
          lastDiff: last.diff,
          netDeltaDiff: last.diff - first.diff,
        }
      : null;

  return { rows, periodSummary };
}

export function computeGeneralStockComparison(
  beforeReport: GeneralStockFileRecord,
  afterReport: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null
): GeneralStockComparisonResult {
  const beforeAn = extractGeneralStockReportAnalytics(beforeReport, mapping);
  const afterAn = extractGeneralStockReportAnalytics(afterReport, mapping);

  const beforeMap = new Map(beforeAn.categories.map((c) => [c.category, c]));
  const afterMap = new Map(afterAn.categories.map((c) => [c.category, c]));

  const categories: GeneralStockCompareCategoryRow[] = GENERAL_STOCK_CATEGORIES.map((cat) => {
    const bCat = beforeMap.get(cat);
    const aCat = afterMap.get(cat);

    const bVarMap = new Map((bCat?.variations || []).map((v) => [v.rawPosition, v]));
    const aVarMap = new Map((aCat?.variations || []).map((v) => [v.rawPosition, v]));
    const varNames = Array.from(new Set([...bVarMap.keys(), ...aVarMap.keys()]));

    const variations: GeneralStockCompareVariationRow[] = varNames
      .map((rawPosition) => {
        const bv = bVarMap.get(rawPosition);
        const av = aVarMap.get(rawPosition);
        const beforeL = bv?.totalL ?? 0;
        const beforeM = bv?.totalM ?? 0;
        const beforeDiff = bv?.diff ?? 0;
        const afterL = av?.totalL ?? 0;
        const afterM = av?.totalM ?? 0;
        const afterDiff = av?.diff ?? 0;
        return {
          rawPosition,
          beforeL,
          beforeM,
          beforeDiff,
          afterL,
          afterM,
          afterDiff,
          deltaL: afterL - beforeL,
          deltaM: afterM - beforeM,
          deltaDiff: afterDiff - beforeDiff,
        };
      })
      .sort(
        (x, y) =>
          Math.abs(y.deltaL) + Math.abs(y.afterL) - (Math.abs(x.deltaL) + Math.abs(x.afterL))
      );

    const beforeL = bCat?.totalL ?? 0;
    const beforeM = bCat?.totalM ?? 0;
    const beforeDiff = bCat?.diff ?? 0;
    const afterL = aCat?.totalL ?? 0;
    const afterM = aCat?.totalM ?? 0;
    const afterDiff = aCat?.diff ?? 0;

    return {
      category: cat,
      color: GENERAL_STOCK_CATEGORY_COLORS[cat],
      beforeL,
      beforeM,
      beforeDiff,
      afterL,
      afterM,
      afterDiff,
      deltaL: afterL - beforeL,
      deltaM: afterM - beforeM,
      deltaDiff: afterDiff - beforeDiff,
      variations,
    };
  }).sort(
    (x, y) =>
      Math.abs(y.deltaL) + Math.abs(y.afterL) - (Math.abs(x.deltaL) + Math.abs(x.afterL))
  );

  return {
    beforeDateLabel: formatIsoDatePtBr(getEffectiveAnalyticsIsoDate(beforeReport, beforeAn)),
    afterDateLabel: formatIsoDatePtBr(getEffectiveAnalyticsIsoDate(afterReport, afterAn)),
    headers: afterAn.headers,
    totals: {
      beforeL: beforeAn.totals.totalL,
      beforeM: beforeAn.totals.totalM,
      beforeDiff: beforeAn.totals.diff,
      afterL: afterAn.totals.totalL,
      afterM: afterAn.totals.totalM,
      afterDiff: afterAn.totals.diff,
      deltaL: afterAn.totals.totalL - beforeAn.totals.totalL,
      deltaM: afterAn.totals.totalM - beforeAn.totals.totalM,
      deltaDiff: afterAn.totals.diff - beforeAn.totals.diff,
    },
    categories,
  };
}

export function buildGeneralStockCloudPayloadData(
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null
): {
  headers: { pos: string; colL: string; colM: string; colN: string };
  buckets: GeneralStockCloudBucket[];
  sampleRows: GeneralStockCloudSampleRow[];
} {
  if (report.isCloudCompact && report.cloudBuckets) {
    return {
      headers: report.cloudHeaders || {
        pos: 'Posição',
        colL: 'Coluna L',
        colM: 'Coluna M',
        colN: 'Diferença',
      },
      buckets: report.cloudBuckets.filter((b) => b.ql >= 0 && b.qm >= 0 && b.ql - b.qm >= 0),
      sampleRows: (report.cloudSampleRows || []).filter(
        (sr) => sr.ql >= 0 && sr.qm >= 0 && sr.ql - sr.qm >= 0
      ),
    };
  }

  const { analytics, unmappedRawRows } = extractGeneralStockReportCore(
    report,
    mapping,
    { includeOngoingDay: true }
  );
  const bucketMap = new Map<string, GeneralStockCloudBucket>();
  const allRowsForSample: GeneralStockRowRecord[] = [];

  const addRowToBucket = (row: GeneralStockRowRecord, catLabel: string) => {
    allRowsForSample.push(row);
    const key = `${row.dateKey}__${catLabel}__${row.rawPosition}`;
    const existing = bucketMap.get(key);
    const sortVal = Number(row.dateKey.replace(/-/g, '')) || 0;
    if (existing) {
      existing.ql += row.qtyL;
      existing.qm += row.qtyM;
      existing.n += 1;
    } else {
      bucketMap.set(key, {
        d: row.dateKey.slice(0, 32),
        l: row.dateLabel.slice(0, 32),
        s: sortVal,
        cd: row.isCalendarDate,
        p: row.rawPosition.slice(0, 80),
        c: catLabel.slice(0, 40),
        ql: row.qtyL,
        qm: row.qtyM,
        n: 1,
      });
    }
  };

  for (const cat of analytics.categories) {
    for (const row of cat.rows) {
      addRowToBucket(row, cat.category);
    }
  }

  // Also include unmapped buckets with their exact origin date so ongoing-day filtering & later De/Para updates work accurately
  if (unmappedRawRows.length > 0) {
    for (const row of unmappedRawRows) {
      addRowToBucket(row, '');
    }
  } else if (analytics.unmapped.length > 0) {
    const fallbackIso = getReportDefaultIsoDate(report);
    const fallbackLabel = formatIsoDatePtBr(fallbackIso);
    const sortVal = Number(fallbackIso.replace(/-/g, '')) || 0;
    const isCal = /^\d{4}-\d{2}-\d{2}$/.test(fallbackIso);
    for (const u of analytics.unmapped) {
      const key = `${fallbackIso}____${u.rawPosition}`;
      bucketMap.set(key, {
        d: fallbackIso.slice(0, 32),
        l: fallbackLabel.slice(0, 32),
        s: sortVal,
        cd: isCal,
        p: u.rawPosition.slice(0, 80),
        c: '',
        ql: u.totalL,
        qm: u.totalM,
        n: u.rowCount,
      });
    }
  }

  let buckets = Array.from(bucketMap.values());
  if (buckets.length > 4200) {
    // Keep top 4000 largest-volume buckets intact and aggregate the long tail per (dateKey, category)
    const sorted = [...buckets].sort(
      (a, b) => Math.abs(b.ql) + Math.abs(b.qm) - (Math.abs(a.ql) + Math.abs(a.qm))
    );
    const kept = sorted.slice(0, 4000);
    const tailMap = new Map<string, GeneralStockCloudBucket>();
    for (const b of sorted.slice(4000)) {
      const tk = `${b.d}__${b.c}`;
      const ex = tailMap.get(tk);
      if (ex) {
        ex.ql += b.ql;
        ex.qm += b.qm;
        ex.n += b.n;
      } else {
        tailMap.set(tk, {
          ...b,
          p: '(Demais variações)',
        });
      }
    }
    buckets = [...kept, ...Array.from(tailMap.values())];
  }

  const sampleRows: GeneralStockCloudSampleRow[] = [];
  if (allRowsForSample.length > 0) {
    const step = Math.max(1, Math.floor(allRowsForSample.length / 350));
    for (let i = 0; i < allRowsForSample.length && sampleRows.length < 350; i += step) {
      const row = allRowsForSample[i];
      if (!row) continue;
      sampleRows.push({
        r: row.rowNumber,
        p: row.rawPosition.slice(0, 60),
        c: (row.category || '').slice(0, 40),
        ql: row.qtyL,
        qm: row.qtyM,
        d: row.dateKey.slice(0, 32),
        dl: row.dateLabel.slice(0, 32),
      });
    }
  }

  return {
    headers: analytics.headers,
    buckets,
    sampleRows,
  };
}

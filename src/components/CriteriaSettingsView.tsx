import React, { useId } from 'react';
import { RotateCcw } from 'lucide-react';
import type {
  CriteriaConfig,
  PickingFamily,
  SheetColumnInfo,
  TransientExtractionResult,
} from '../types/warehouse';
import { formatPtBrNumber } from '../utils/excelParser';

interface CriteriaSettingsViewProps {
  criteria: CriteriaConfig;
  columns: SheetColumnInfo[];
  extraction: TransientExtractionResult;
  onUpdateCriteria: (next: CriteriaConfig) => void;
  onResetDefault: () => void;
}

const FAMILIES: PickingFamily[] = ['PICSHORT', 'SUBIDA', 'RUA'];

export const CriteriaSettingsView: React.FC<CriteriaSettingsViewProps> = ({
  criteria,
  columns,
  extraction,
  onUpdateCriteria,
  onResetDefault,
}) => {
  const uid = useId();
  const toggleFamily = (fam: PickingFamily) => {
    onUpdateCriteria({
      ...criteria,
      enabledFamilies: {
        ...criteria.enabledFamilies,
        [fam]: !criteria.enabledFamilies[fam],
      },
    });
  };

  const setAlertLimit = (fam: PickingFamily, raw: string) => {
    const trimmed = raw.trim();
    const num = trimmed === '' ? null : Number(trimmed);
    onUpdateCriteria({
      ...criteria,
      alerts: {
        ...criteria.alerts,
        [fam]: num !== null && Number.isFinite(num) && num >= 0 ? num : null,
      },
    });
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4 rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-5 backdrop-blur-md">
        <div>
          <h2 className="text-sm font-semibold text-white">
            Critérios de Leitura, Filtros e Alertas
          </h2>
          <p className="mt-0.5 text-xs text-slate-400">
            Padrão pré-configurado nas colunas C (Posição), L (Quantidade) e S (Data).
          </p>
        </div>

        <button
          type="button"
          onClick={onResetDefault}
          className="inline-flex items-center gap-2 rounded-full border border-white/15 bg-[#0B0D11] px-4 py-2 text-xs font-medium text-slate-200 hover:border-white/30 whitespace-nowrap shrink-0"
        >
          <RotateCcw className="h-3.5 w-3.5" />
          Restaurar Padrão C · L · S
        </button>
      </div>

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
        {/* Column Mapping */}
        <div className="rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-5 backdrop-blur-md">
          <h3 className="text-sm font-semibold text-white">Mapeamento de Colunas da Planilha</h3>
          <p className="mt-1 text-xs text-slate-400">
            Altere somente se o arquivo usar letras de coluna diferentes de C, L e S.
          </p>

          <div className="mt-5 space-y-4">
            <div>
              <label htmlFor={`${uid}-pos-col`} className="block text-xs font-medium text-slate-300">
                Coluna de Posição (Padrão: C)
              </label>
              <select
                id={`${uid}-pos-col`}
                name="criteria-position-col"
                value={criteria.positionColLetter}
                onChange={(e) =>
                  onUpdateCriteria({ ...criteria, positionColLetter: e.target.value })
                }
                className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                {columns.map((col) => (
                  <option key={col.letter} value={col.letter}>
                    Coluna {col.letter} — {col.header}
                    {col.sampleValues.length > 0 ? ` (ex: ${col.sampleValues[0]})` : ''}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor={`${uid}-qty-col`} className="block text-xs font-medium text-slate-300">
                Coluna de Quantidade / Saldo (Padrão: L)
              </label>
              <select
                id={`${uid}-qty-col`}
                name="criteria-quantity-col"
                value={criteria.quantityColLetter}
                onChange={(e) =>
                  onUpdateCriteria({ ...criteria, quantityColLetter: e.target.value })
                }
                className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                {columns.map((col) => (
                  <option key={col.letter} value={col.letter}>
                    Coluna {col.letter} — {col.header}
                    {col.sampleValues.length > 0 ? ` (ex: ${col.sampleValues[0]})` : ''}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor={`${uid}-date-col`} className="block text-xs font-medium text-slate-300">
                Coluna de Dia / Comparação (Padrão: S)
              </label>
              <select
                id={`${uid}-date-col`}
                name="criteria-date-col"
                value={criteria.dateColLetter}
                onChange={(e) =>
                  onUpdateCriteria({ ...criteria, dateColLetter: e.target.value })
                }
                className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
              >
                {columns.map((col) => (
                  <option key={col.letter} value={col.letter}>
                    Coluna {col.letter} — {col.header}
                    {col.sampleValues.length > 0 ? ` (ex: ${col.sampleValues[0]})` : ''}
                  </option>
                ))}
              </select>
            </div>

            <div className="border-t border-white/[0.08] pt-4">
              <label
                htmlFor={`${uid}-has-header`}
                className="flex cursor-pointer items-center gap-2.5 text-xs font-medium text-slate-300 select-none"
              >
                <input
                  id={`${uid}-has-header`}
                  name="criteria-has-header"
                  type="checkbox"
                  checked={criteria.hasHeaderRow}
                  onChange={(e) =>
                    onUpdateCriteria({ ...criteria, hasHeaderRow: e.target.checked })
                  }
                  className="h-4 w-4 rounded border-white/20 bg-[#0B0D11] text-blue-600"
                />
                A linha 1 contém títulos de cabeçalho
              </label>
            </div>
          </div>
        </div>

        {/* Filter & Threshold Criteria */}
        <div className="rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-5 backdrop-blur-md">
          <h3 className="text-sm font-semibold text-white">
            Regras de Filtragem e Limites
          </h3>
          <p className="mt-1 text-xs text-slate-400">
            Critérios numéricos na Coluna {criteria.quantityColLetter} e metas por posição.
          </p>

          <div className="mt-5 space-y-5">
            <div>
              <span className="block text-xs font-medium text-slate-300">
                Posições Monitoradas (Coluna {criteria.positionColLetter})
              </span>
              <div className="mt-2 flex flex-wrap gap-3">
                {FAMILIES.map((fam) => (
                  <label
                    key={fam}
                    htmlFor={`${uid}-fam-${fam}`}
                    className="flex cursor-pointer items-center gap-2 rounded-lg border border-white/10 bg-[#0B0D11] px-3 py-2 font-mono text-xs font-medium text-slate-200 hover:border-white/25 select-none"
                  >
                    <input
                      id={`${uid}-fam-${fam}`}
                      name={`criteria-family-${fam}`}
                      type="checkbox"
                      checked={criteria.enabledFamilies[fam]}
                      onChange={() => toggleFamily(fam)}
                      className="h-3.5 w-3.5 rounded border-white/20 bg-[#0B0D11] text-blue-600"
                    />
                    {fam}
                  </label>
                ))}
              </div>
            </div>

            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label htmlFor={`${uid}-min-qty`} className="block text-xs font-medium text-slate-300">
                  Quantidade Mínima
                </label>
                <input
                  id={`${uid}-min-qty`}
                  name="criteria-min-qty"
                  type="number"
                  value={criteria.minQty}
                  onChange={(e) => onUpdateCriteria({ ...criteria, minQty: e.target.value })}
                  placeholder="Sem mínimo"
                  className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label htmlFor={`${uid}-max-qty`} className="block text-xs font-medium text-slate-300">
                  Quantidade Máxima
                </label>
                <input
                  id={`${uid}-max-qty`}
                  name="criteria-max-qty"
                  type="number"
                  value={criteria.maxQty}
                  onChange={(e) => onUpdateCriteria({ ...criteria, maxQty: e.target.value })}
                  placeholder="Sem máximo"
                  className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                />
              </div>
            </div>

            <div>
              <label htmlFor={`${uid}-text-filter`} className="block text-xs font-medium text-slate-300">
                Filtro de Texto na Variação (ex: 01, RUAA)
              </label>
              <input
                id={`${uid}-text-filter`}
                name="criteria-text-filter"
                type="text"
                value={criteria.textFilter}
                onChange={(e) => onUpdateCriteria({ ...criteria, textFilter: e.target.value })}
                placeholder="Ex: RUAA ou 01"
                className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
              />
            </div>

            <label
              htmlFor={`${uid}-exclude-zero`}
              className="flex cursor-pointer items-center gap-2.5 text-xs font-medium text-slate-300 select-none"
            >
              <input
                id={`${uid}-exclude-zero`}
                name="criteria-exclude-zero"
                type="checkbox"
                checked={criteria.excludeZeroQty}
                onChange={(e) =>
                  onUpdateCriteria({ ...criteria, excludeZeroQty: e.target.checked })
                }
                className="h-4 w-4 rounded border-white/20 bg-[#0B0D11] text-blue-600"
              />
              Ignorar linhas com quantidade igual a zero
            </label>

            <div className="border-t border-white/[0.08] pt-4">
              <span className="block text-xs font-medium text-slate-300">
                Limite de Alerta (unid.)
              </span>
              <div className="mt-2 grid grid-cols-3 gap-3">
                {FAMILIES.map((fam) => (
                  <div key={fam}>
                    <label
                      htmlFor={`${uid}-alert-${fam}`}
                      className="block font-mono text-[11px] text-slate-400"
                    >
                      {fam}
                    </label>
                    <input
                      id={`${uid}-alert-${fam}`}
                      name={`criteria-alert-${fam}`}
                      type="number"
                      min={0}
                      value={criteria.alerts[fam] ?? ''}
                      onChange={(e) => setAlertLimit(fam, e.target.value)}
                      placeholder="Ex: 500"
                      className="mt-1 h-8 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-2.5 font-mono text-xs text-white placeholder:text-slate-600 focus:border-blue-500 focus:outline-none"
                    />
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Audit of Ignored Positions */}
      <div className="overflow-hidden rounded-2xl border border-white/[0.09] bg-[#101217]/65 backdrop-blur-md">
        <div className="border-b border-white/[0.08] px-5 py-4">
          <h3 className="text-sm font-semibold text-white">
            Auditoria de Outras Posições Ignoradas na Coluna {criteria.positionColLetter}
          </h3>
          <p className="mt-0.5 text-xs text-slate-400">
            Endereços fora dos padrões PICSHORT, SUBIDA e RUA encontrados no arquivo.
          </p>
        </div>

        {extraction.ignoredPositions.length === 0 ? (
          <div className="px-5 py-6 text-xs text-slate-400">
            Todas as posições preenchidas na coluna {criteria.positionColLetter} correspondem aos padrões PICSHORT, SUBIDA ou RUA.
          </div>
        ) : (
          <div className="max-h-72 overflow-y-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                  <th className="px-5 py-2.5 font-semibold">Valor Encontrado</th>
                  <th className="px-4 py-2.5 text-right font-semibold">Linhas</th>
                  <th className="px-5 py-2.5 text-right font-semibold">
                    Soma Coluna {criteria.quantityColLetter}
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.06]">
                {extraction.ignoredPositions.slice(0, 50).map((item) => (
                  <tr key={item.value} className="h-9 hover:bg-white/[0.03]">
                    <td className="px-5 py-2 font-mono text-slate-200">{item.value}</td>
                    <td className="px-4 py-2 text-right font-mono text-slate-400 tabular-nums">
                      {formatPtBrNumber(item.count)}
                    </td>
                    <td className="px-5 py-2 text-right font-mono text-slate-200 tabular-nums">
                      {formatPtBrNumber(item.totalQty)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};

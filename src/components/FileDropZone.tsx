import React, { useRef, useState } from 'react';
import { Download, FileSpreadsheet, Upload } from 'lucide-react';

interface FileDropZoneProps {
  mode?: 'picking' | 'sorter' | 'estoque_geral' | 'recebimento' | 'expedicao';
  onFilesSelected: (files: File[]) => void;
  onLoadDemo?: () => void;
  onDownloadTemplate?: () => void;
  isLoading: boolean;
  error: string | null;
}

export const FileDropZone: React.FC<FileDropZoneProps> = ({
  mode = 'picking',
  onFilesSelected,
  onLoadDemo,
  onDownloadTemplate,
  isLoading,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const isSorter = mode === 'sorter';
  const isGeneralStock = mode === 'estoque_geral';
  const isRecebimento = mode === 'recebimento';
  const isExpedicao = mode === 'expedicao';
  const isSector = isRecebimento || isExpedicao;
  const sectorName = isRecebimento ? 'RECEBIMENTO' : 'EXPEDIÇÃO';

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const files = Array.from(e.dataTransfer.files || []);
    if (files.length > 0) onFilesSelected(files);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (files.length > 0) onFilesSelected(files);
    e.target.value = '';
  };

  return (
    <div className="mx-auto max-w-4xl py-8">
      <div className="mb-8">
        <p className="font-mono text-xs font-medium tracking-wider text-[#DFC48F]">
          {isGeneralStock
            ? 'ESTOQUE GERAL · ABA PRINCIPAL CONSOLIDADA'
            : isSorter
              ? 'SORTER · COLUNAS F, G, H E PRAZO DE AJUSTE'
              : isRecebimento
                ? 'RECEBIMENTO · ON HAND, ALLOCATED E QTY ALOCÁVEL'
                : isExpedicao
                  ? 'EXPEDIÇÃO · PEÇAS (J), OLPN (B), SKU (C) E PLT (D)'
                  : 'PICKING · POSIÇÕES TRANSITÓRIAS (C, L E S)'}
        </p>
        <h1 className="mt-2 text-2xl font-semibold tracking-tight text-white sm:text-3xl [text-wrap:balance]">
          {isGeneralStock
            ? 'Estoque Geral · Recebimento de Planilhas'
            : isSorter
              ? 'Painel do Sorter (Colunas F, G, H) e Alertas de Ajuste'
              : isRecebimento
                ? 'Painel de Recebimento · Saldos por Setor e Alertas de Prazo'
                : isSector
                  ? 'Painel de Expedição · Visão Geral e Vínculo PLT → OLPN → SKU'
                  : 'Painel de Posições Transitórias e Comparativo de Extrações'}
        </h1>
        <p className="mt-2 max-w-2xl text-sm leading-relaxed text-slate-400">
          {isGeneralStock ? (
            <>
              Envie a planilha <strong className="text-slate-200">Gestão - Posições Transitórias</strong> para manter o De/Para atualizado, e o{' '}
              <strong className="text-slate-200">Relatório de Estoque CDA</strong> para consolidar a visão executiva por FASE.
            </>
          ) : isSorter ? (
            <>
              Anexe a planilha do Sorter em qualquer extensão Excel ou CSV. O painel soma o total da{' '}
              <span className="font-mono text-slate-200">Coluna F</span> e da{' '}
              <span className="font-mono text-slate-200">Coluna G</span>, calcula a{' '}
              <span className="text-slate-200">Diferença</span> geral e por Sorter na{' '}
              <span className="font-mono text-slate-200">Coluna H (SORTER01, SORTER02, SORTER03)</span>{' '}
              com alertas de <span className="text-amber-300">até 48h</span> e{' '}
              <span className="text-red-300">acima de 1 semana (passível de ajuste)</span>.
            </>
          ) : isRecebimento ? (
            <>
              Anexe sua planilha Excel ou CSV para consultar por setor os saldos de{' '}
              <span className="font-mono text-slate-200">On Hand (L)</span>,{' '}
              <span className="font-mono text-slate-200">Allocated (M)</span> e{' '}
              <span className="font-mono text-slate-200">QTY Alocável (N)</span> com alertas de prazo pela{' '}
              <span className="font-mono text-slate-200">Coluna S</span> (48h, até 1 semana e acima de 1 semana).
            </>
          ) : isExpedicao ? (
            <>
              Anexe sua planilha de <span className="text-slate-200">{sectorName}</span> em qualquer extensão Excel ou CSV. O painel lê automaticamente a soma de{' '}
              <span className="font-mono text-slate-200">Peças (Col. J)</span> e a contagem única (sem duplicadas) de{' '}
              <span className="font-mono text-slate-200">OLPN (Col. B)</span>,{' '}
              <span className="font-mono text-slate-200">SKUs (Col. C)</span> e{' '}
              <span className="font-mono text-slate-200">Pallets / PLT (Col. D)</span>, vinculando{' '}
              <span className="text-slate-200">PLT → OLPN → SKU</span>.
            </>
          ) : (
            <>
              Anexe sua planilha em qualquer extensão Excel ou CSV. O painel lê automaticamente{' '}
              <span className="font-mono text-slate-200">PICSHORT</span>,{' '}
              <span className="font-mono text-slate-200">SUBIDA</span> e{' '}
              <span className="font-mono text-slate-200">RUA</span> e grava o histórico para calcular{' '}
              <span className="text-slate-200">Recuperados e Pendentes</span> entre extrações.
            </>
          )}
        </p>
      </div>

      <div
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        onClick={() => inputRef.current?.click()}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            inputRef.current?.click();
          }
        }}
        className={`glow-card group cursor-pointer rounded-2xl border-2 border-dashed p-10 text-center backdrop-blur-md transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#DFC48F] ${
          isDragging
            ? 'border-[#DFC48F] bg-[#DFC48F]/10'
            : 'border-white/[0.14] bg-[#0B0E14]/65 hover:border-[#DFC48F]/45 hover:bg-[#11151E]/75'
        }`}
      >
        <input
          id="dropzone-spreadsheet-input"
          name="dropzone-spreadsheet-input"
          aria-label="Selecionar planilhas para upload"
          ref={inputRef}
          type="file"
          multiple
          accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.csv,.tsv,.txt,.xml,.html"
          onChange={handleFileChange}
          className="hidden"
        />

        <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl border border-white/10 bg-white/[0.04] text-slate-300 transition-colors group-hover:border-[#DFC48F]/45 group-hover:bg-[#DFC48F]/12 group-hover:text-[#DFC48F]">
          {isLoading ? (
            <div className="h-5 w-5 animate-spin rounded-full border-2 border-[#8BE2EE] border-t-transparent" />
          ) : (
            <Upload className="h-5 w-5" />
          )}
        </div>

        <h2 className="mt-4 text-base font-semibold text-white">
          {isLoading
            ? 'Processando planilhas...'
            : 'Arraste uma ou mais planilhas aqui ou clique para selecionar'}
        </h2>
        <p className="mt-1.5 text-xs text-slate-400">
          Extensões aceitas: .xlsx, .xls, .xlsm, .xlsb, .ods, .csv, .tsv, .txt · Seleção múltipla liberada
        </p>

        <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
          <span className="inline-flex items-center gap-2 rounded-full border border-[#DFC48F]/35 bg-white/[0.06] px-5 py-2 text-xs font-medium text-[#F3E1B9] transition-all group-hover:border-white/40 group-hover:bg-gradient-to-r group-hover:from-[#E3B868] group-hover:via-[#E5D3A8] group-hover:to-[#98E2EC] group-hover:text-[#11151C] whitespace-nowrap shrink-0">
            <FileSpreadsheet className="h-4 w-4" />
            Selecionar Arquivos
          </span>
        </div>
      </div>

      {error && (
        <div className="mt-4 rounded-xl border border-red-500/30 bg-red-500/10 px-4 py-3 text-sm text-red-200">
          <span className="font-semibold">Erro ao ler o arquivo:</span> {error}
        </div>
      )}

      {(onDownloadTemplate || onLoadDemo) && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-4 border-t border-white/[0.08] pt-6">
          <div className="text-xs text-slate-400">
            Deseja testar o painel agora? Carregue um conjunto de exemplo ou baixe o modelo.
          </div>
          <div className="flex flex-wrap items-center gap-3">
            {onDownloadTemplate && (
              <button
                type="button"
                onClick={onDownloadTemplate}
                className="inline-flex items-center gap-2 rounded-full border border-white/15 bg-[#0D1118] px-4 py-2 text-xs font-medium text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:text-[#F3E1B9] whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                Baixar Modelo (.xlsx)
              </button>
            )}
            {onLoadDemo && (
              <button
                type="button"
                onClick={onLoadDemo}
                className="inline-flex items-center gap-2 rounded-full border border-white/35 bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] px-4 py-2 text-xs font-semibold text-[#11151C] shadow-[0_0_20px_rgba(227,184,104,0.22),0_0_24px_rgba(125,224,238,0.18)] transition-all hover:brightness-105 whitespace-nowrap shrink-0"
              >
                Carregar Planilha de Exemplo
              </button>
            )}
          </div>
        </div>
      )}

      <div className="mt-8 grid grid-cols-1 gap-4 border-t border-white/[0.08] pt-8 sm:grid-cols-3">
        <div
          className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-delay': '0s' } as React.CSSProperties}
        >
          <div className="flex items-center justify-between">
            <span className="text-xs font-semibold text-white">
              {isGeneralStock
                ? '1. Gestão - Posições Transitórias'
                : isSorter
                  ? 'Colunas F e G · Diferença'
                  : isExpedicao
                    ? 'Agrupamento Automático'
                    : 'Coluna C · Posição'}
            </span>
            <span className="font-mono text-xs font-semibold text-cyan-400">
              {isGeneralStock ? 'DE/PARA' : isSorter ? 'COL F / G' : isExpedicao ? 'SETOR' : 'COL C'}
            </span>
          </div>
          <p className="mt-2 text-xs leading-relaxed text-slate-400">
            {isGeneralStock ? (
              <>
                Importa a planilha de posições para vincular automaticamente cada endereço à sua respectiva FASE.
              </>
            ) : isSorter ? (
              <>
                Soma o total da <span className="font-mono text-slate-200">Coluna F</span> e o total da{' '}
                <span className="font-mono text-slate-200">Coluna G</span> para apurar a{' '}
                <span className="font-mono text-slate-200">Diferença</span> geral e por Sorter.
              </>
            ) : isRecebimento ? (
              <>
                Filtra posições iniciadas por número (<span className="font-mono text-slate-200">1 a 1000 → NUMEROS</span>) e pelos prefixos <span className="font-mono text-slate-200">AJUSTEREC, AJUSTESTR, CQ, DEVO, HIGHTIMEPICK, HIGHTIMEREIT, IMPAJUSTE, IMPORTED, IMPPREARM, MESAPROC, PREARM e STRC</span>, unificando variações.
              </>
            ) : isExpedicao ? (
              <>
                Detecta automaticamente a coluna de posição, doca, endereço ou etapa da planilha (com opção de ajuste a qualquer momento).
              </>
            ) : (
              <>
                Filtra <span className="font-mono text-slate-200">PICSHORT</span>,{' '}
                <span className="font-mono text-slate-200">SUBIDA</span> e consolida todas as variações de{' '}
                <span className="font-mono text-slate-200">RUA</span> (RUAA, RUAB, RUAC...) em uma só posição.
              </>
            )}
          </p>
        </div>

        <div
          className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-delay': '-2.2s' } as React.CSSProperties}
        >
          <div className="flex items-center justify-between">
            <span className="text-xs font-semibold text-white">
              {isGeneralStock
                ? '2. Relatório de Estoque CDA'
                : isSorter
                  ? 'Coluna H · Sorters'
                  : isRecebimento
                    ? 'Colunas L, M e N · Saldos'
                    : isExpedicao
                      ? 'Volumes e Saldos'
                      : 'Coluna L · Quantidade'}
            </span>
            <span className="font-mono text-xs font-semibold text-amber-400">
              {isGeneralStock
                ? 'FASE'
                : isSorter
                  ? 'COL H'
                  : isRecebimento
                    ? 'COL L / M / N'
                    : isExpedicao
                      ? 'QTD'
                      : 'COL L'}
            </span>
          </div>
          <p className="mt-2 text-xs leading-relaxed text-slate-400">
            {isGeneralStock
              ? 'Consolida automaticamente os saldos totais, alocados e disponíveis com os títulos originais do relatório.'
              : isSorter
                ? 'Separa automaticamente os totais e alertas entre SORTER01, SORTER02, SORTER03 e o consolidado Geral.'
                : isRecebimento
                  ? 'Soma por setor os totais de On Hand (Coluna L), Allocated (Coluna M) e QTY Alocável (Coluna N).'
                  : 'Soma os saldos disponíveis por posição e por data para montar os cartões e o gráfico empilhado.'}
          </p>
        </div>

        <div
          className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-delay': '-4.4s' } as React.CSSProperties}
        >
          <div className="flex items-center justify-between">
            <span className="text-xs font-semibold text-white">
              {isGeneralStock
                ? 'Alertas e Filtro por Mês'
                : isSorter
                  ? 'Regra de Prazo e Ajuste'
                  : isRecebimento
                    ? 'Coluna S · Alertas de Prazo'
                    : isExpedicao
                      ? 'Histórico e Comparativo'
                      : 'Coluna S · Data'}
            </span>
            <span className="font-mono text-xs font-semibold text-violet-400">
              {isGeneralStock
                ? 'VISÃO GERAL'
                : isSorter || isRecebimento
                  ? '48H / 7D'
                  : isExpedicao
                    ? 'DATAS'
                    : 'COL S'}
            </span>
          </div>
          <p className="mt-2 text-xs leading-relaxed text-slate-400">
            {isGeneralStock
              ? 'Exibe visão executiva das posições por FASE com filtros por mês, datas, alertas e detalhamento por endereço.'
              : isSorter
                ? 'Até 48h: alerta de decisão (não ajusta). De 48h a 1 semana: alerta crítico. Acima de 1 semana: saldo passível de ajuste.'
                : isRecebimento
                  ? 'Classifica os saldos automaticamente em Até 48h, Até 1 Semana e Acima de 1 Semana com detalhamento por setor.'
                  : 'Usa as datas ordenadas da mais antiga até a atual para comparação e cálculo de recuperados e pendentes.'}
          </p>
        </div>
      </div>
    </div>
  );
};

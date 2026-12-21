import { useState } from 'react';
import { Check, Link2, Pencil } from 'lucide-react';

interface ShareLinksBoxProps {
  viewUrl: string;
  editUrl: string | null;
  inputIdPrefix: string;
}

/**
 * Exibe os dois links do painel, sempre montados a partir da origem atual do app:
 * visualização (somente leitura) e edição (permite anexar arquivos).
 */
export function ShareLinksBox({ viewUrl, editUrl, inputIdPrefix }: ShareLinksBoxProps) {
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const copyLink = async (id: string, url: string) => {
    let copied = false;
    try {
      await navigator.clipboard.writeText(url);
      copied = true;
    } catch {
      copied = false;
    }
    if (!copied) return;
    setCopiedId(id);
    setTimeout(() => {
      setCopiedId((prev) => (prev === id ? null : prev));
    }, 2600);
  };

  const rows = [
    {
      id: 'view',
      url: viewUrl,
      label: 'COPIAR LINK DE VISUALIZAÇÃO',
      hint: 'Somente leitura',
      Icon: Link2,
    },
    ...(editUrl
      ? [
          {
            id: 'edit',
            url: editUrl,
            label: 'COPIAR LINK DE EDIÇÃO',
            hint: 'Permite anexar arquivos',
            Icon: Pencil,
          },
        ]
      : []),
  ];

  return (
    <div className="space-y-2">
      {rows.map(({ id, url, label, hint, Icon }) => (
        <div
          key={id}
          className="flex flex-wrap items-center gap-2 rounded-lg border border-emerald-500/25 bg-[#0B0D11]/80 px-3 py-2"
        >
          <span className="font-mono text-[9.5px] uppercase tracking-wider text-emerald-300/80 whitespace-nowrap shrink-0">
            {hint}
          </span>
          <input
            id={`${inputIdPrefix}-share-url-input-${id}`}
            name={`${inputIdPrefix}ShareUrl-${id}`}
            type="text"
            readOnly
            value={url}
            onFocus={(e) => e.currentTarget.select()}
            aria-label={`Link do dashboard (${hint})`}
            className="min-w-0 flex-1 bg-transparent font-mono text-[11px] text-emerald-100 focus:outline-none"
          />
          <button
            type="button"
            onClick={() => void copyLink(id, url)}
            className="inline-flex items-center gap-1.5 rounded-full border border-emerald-400/35 bg-emerald-500/20 px-3 py-1 font-mono text-[10px] font-semibold text-emerald-100 hover:bg-emerald-500/30 whitespace-nowrap shrink-0"
          >
            {copiedId === id ? (
              <>
                <Check className="h-3 w-3" />
                COPIADO
              </>
            ) : (
              <>
                <Icon className="h-3 w-3" />
                {label}
              </>
            )}
          </button>
        </div>
      ))}
    </div>
  );
}

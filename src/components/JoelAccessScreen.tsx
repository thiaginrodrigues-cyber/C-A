import React, { useState } from 'react';
import { AlertCircle, ArrowRight, Eye, EyeOff, Loader2, Lock } from 'lucide-react';

// Hash SHA-256 da senha de acesso padrão (nunca armazenar a senha em texto puro)
const ACCESS_PASSWORD_SHA256 =
  'ec256510d3a47d38a2c919efbd4cb32aa757024650db39b9ff0f592484c32101';

const JOEL_SESSION_STORAGE_KEY = 'joel_access_session_v1';
const JOEL_SESSION_AUTHENTICATED_VALUE = 'authenticated';

export function hasActiveJoelSession(): boolean {
  try {
    return (
      typeof window !== 'undefined' &&
      window.sessionStorage.getItem(JOEL_SESSION_STORAGE_KEY) ===
        JOEL_SESSION_AUTHENTICATED_VALUE
    );
  } catch {
    return false;
  }
}

export function markJoelSessionUnlocked(): void {
  try {
    if (typeof window !== 'undefined') {
      window.sessionStorage.setItem(
        JOEL_SESSION_STORAGE_KEY,
        JOEL_SESSION_AUTHENTICATED_VALUE
      );
    }
  } catch {
    // Sessão segue ativa em memória caso o storage do navegador esteja bloqueado
  }
}

export function clearJoelSession(): void {
  try {
    if (typeof window !== 'undefined') {
      window.sessionStorage.removeItem(JOEL_SESSION_STORAGE_KEY);
    }
  } catch {
    // Ignora erro de acesso ao storage
  }
}

async function computeSha256Hex(input: string): Promise<string> {
  if (typeof window === 'undefined' || !window.crypto?.subtle) {
    throw new Error('Web Crypto API indisponível neste ambiente.');
  }
  const encoded = new TextEncoder().encode(input);
  const digestBuffer = await window.crypto.subtle.digest('SHA-256', encoded);
  return Array.from(new Uint8Array(digestBuffer))
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');
}

function constantTimeHexEqual(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

const STATIC_DUST_SPECKS: ReadonlyArray<{ x: number; y: number; r: number; o: number }> = [
  { x: 27.5, y: 27.2, r: 1.25, o: 0.45 },
  { x: 29.8, y: 34.4, r: 1.0, o: 0.34 },
  { x: 32.1, y: 21.8, r: 1.15, o: 0.42 },
  { x: 34.6, y: 41.2, r: 1.3, o: 0.38 },
  { x: 66.8, y: 23.4, r: 1.1, o: 0.44 },
  { x: 69.5, y: 28.6, r: 1.4, o: 0.48 },
  { x: 71.2, y: 36.1, r: 1.05, o: 0.36 },
  { x: 65.4, y: 40.5, r: 1.15, o: 0.32 },
  { x: 50.4, y: 72.8, r: 1.15, o: 0.54 },
  { x: 53.1, y: 73.2, r: 0.95, o: 0.44 },
];

interface JoelAccessScreenProps {
  onAuthenticated: () => void;
}

export function JoelAccessScreen({ onAuthenticated }: JoelAccessScreenProps) {
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isVerifying, setIsVerifying] = useState(false);

  const handleSubmit = async (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (isVerifying) return;

    if (!password) {
      setErrorMessage('Informe a senha de acesso para continuar.');
      return;
    }

    setIsVerifying(true);
    setErrorMessage(null);

    try {
      const candidateHash = await computeSha256Hex(password);
      if (constantTimeHexEqual(candidateHash, ACCESS_PASSWORD_SHA256)) {
        markJoelSessionUnlocked();
        setPassword('');
        onAuthenticated();
      } else {
        setErrorMessage('Senha de acesso incorreta. Verifique e tente novamente.');
      }
    } catch {
      setErrorMessage(
        'Não foi possível validar a senha neste ambiente. Utilize uma conexão segura (HTTPS).'
      );
    } finally {
      setIsVerifying(false);
    }
  };

  return (
    <main className="relative flex min-h-screen w-full flex-col items-center justify-between overflow-hidden bg-[#050709] px-6 py-8 text-slate-100 sm:py-10">
      {/* Static deep obsidian circular backdrop with subtle brushed texture */}
      <div
        aria-hidden="true"
        className="pointer-events-none absolute inset-0"
        style={{
          backgroundImage: [
            'radial-gradient(circle 48vmax at 50% 42%, #0E1117 0%, #090B0F 42%, #050709 78%)',
            'repeating-radial-gradient(circle at 50% 44%, rgba(255, 255, 255, 0.013) 0px, rgba(255, 255, 255, 0.013) 1px, transparent 1px, transparent 15px)',
          ].join(', '),
        }}
      />

      {/* Static subtle concentric rings + golden dust specks (fade in once with the intro) */}
      <svg
        aria-hidden="true"
        className="joel-intro-halo pointer-events-none absolute inset-0 h-full w-full"
        viewBox="0 0 1440 900"
        preserveAspectRatio="xMidYMid slice"
        fill="none"
      >
        <g stroke="#FFFFFF" strokeOpacity="0.024" strokeWidth="1">
          <circle cx="720" cy="400" r="275" />
          <circle cx="720" cy="400" r="390" />
          <circle cx="720" cy="400" r="515" />
          <circle cx="720" cy="400" r="645" />
        </g>
        {STATIC_DUST_SPECKS.map((p, idx) => (
          <circle
            key={idx}
            cx={(p.x / 100) * 1440}
            cy={(p.y / 100) * 900}
            r={p.r}
            fill="#F4D78E"
            opacity={p.o}
          />
        ))}
      </svg>

      {/* Top spacer for exact vertical balance */}
      <div className="h-2 sm:h-4" />

      {/* Center Core Composition — Expands From Depth, Then Ultra-Subtle Pulse */}
      <div className="relative z-10 flex w-full max-w-[520px] flex-col items-center">
        <div className="relative flex flex-col items-center justify-center">
          {/* Brief minimalist light-line sweep before the monogram expands forward */}
          <div
            aria-hidden="true"
            className="joel-intro-horizon pointer-events-none absolute top-1/2 h-[1px] w-64 -translate-y-1/2 bg-gradient-to-r from-transparent via-[#DFC48F]/80 to-transparent sm:w-80"
          />

          {/* Soft ambient cyan & gold aura behind the transparent monogram */}
          <div
            aria-hidden="true"
            className="joel-intro-halo pointer-events-none absolute -inset-x-10 -inset-y-8"
          >
            <div
              className="joel-aura-pulse h-full w-full rounded-full blur-3xl"
              style={{
                background:
                  'radial-gradient(circle at 46% 36%, rgba(86, 208, 232, 0.19), transparent 52%), radial-gradient(circle at 58% 66%, rgba(224, 185, 110, 0.17), transparent 56%)',
              }}
            />
          </div>

          {/* Transparent 3D JOEL Monogram — expands smoothly from depth, then pulses gently */}
          <div className="joel-intro-logo relative flex flex-col items-center">
            <img
              src="/assets/joel-logo-3d.png"
              alt="Logotipo 3D JOEL"
              draggable={false}
              className="joel-logo-pulse h-auto w-[260px] select-none object-contain sm:w-[345px] md:w-[380px]"
            />

            <span className="joel-intro-sign mt-1 self-end pr-2 text-[10px] font-medium tracking-[0.28em] text-[#D8BD90]/90 select-none sm:pr-3 sm:text-[11px]">
              JOEL
            </span>
          </div>
        </div>

        {/* Title in uppercase champagne gold */}
        <h1 className="joel-intro-title mt-6 text-center text-base font-semibold uppercase tracking-[0.08em] text-[#DFC48F] sm:mt-7 sm:text-[21px]">
          PLATAFORMA OPERACIONAL
        </h1>

        {/* Open Borderless Password Field + Luminous Gold-to-Cyan Pill Button */}
        <form
          onSubmit={handleSubmit}
          noValidate
          className="mt-14 flex w-full max-w-[430px] flex-col items-center sm:mt-16"
        >
          <div className="joel-intro-field group relative w-full">
            <div
              aria-hidden="true"
              className="pointer-events-none absolute inset-x-10 bottom-0 h-8 rounded-full opacity-60 blur-xl transition-opacity duration-200 group-focus-within:opacity-95"
              style={{
                background:
                  'radial-gradient(ellipse at 52% 100%, rgba(218, 179, 108, 0.3), transparent 72%)',
              }}
            />

            <div className="relative flex h-12 w-full items-center px-1.5">
              <Lock
                className="h-[18px] w-[18px] shrink-0 text-[#C8A86B] transition-colors duration-200 group-focus-within:text-[#E6C783]"
                strokeWidth={1.6}
                aria-hidden="true"
              />

              <input
                id="joel-access-password"
                name="password"
                type={showPassword ? 'text' : 'password'}
                value={password}
                onChange={(e) => {
                  setPassword(e.target.value);
                  if (errorMessage) setErrorMessage(null);
                }}
                autoFocus
                autoComplete="current-password"
                placeholder="Senha de acesso"
                aria-label="Senha de acesso"
                disabled={isVerifying}
                aria-invalid={Boolean(errorMessage)}
                aria-describedby={errorMessage ? 'joel-access-error' : undefined}
                className="h-full w-full bg-transparent px-3.5 text-[15px] text-slate-100 placeholder:text-[#7E8594] focus:outline-none"
              />

              <button
                type="button"
                onClick={() => setShowPassword((prev) => !prev)}
                aria-label={showPassword ? 'Ocultar senha' : 'Exibir senha'}
                className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-[#8D94A3] transition-colors hover:text-[#DFC48F] focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#DFC48F]/40"
              >
                {showPassword ? (
                  <EyeOff className="h-[18px] w-[18px]" strokeWidth={1.6} aria-hidden="true" />
                ) : (
                  <Eye className="h-[18px] w-[18px]" strokeWidth={1.6} aria-hidden="true" />
                )}
              </button>
            </div>

            {/* Crisp Luminous Bottom Golden Hairline */}
            <div
              aria-hidden="true"
              className={`h-[1px] w-full transition-all duration-200 ${
                errorMessage
                  ? 'bg-gradient-to-r from-rose-500/40 via-rose-400 to-rose-500/40'
                  : 'bg-gradient-to-r from-[#9F834F]/50 via-[#E2C488]/95 to-[#9F834F]/50 group-focus-within:via-[#9AE0EA]'
              }`}
            />
          </div>

          {errorMessage && (
            <div
              id="joel-access-error"
              role="alert"
              className="mt-3 flex items-center justify-center gap-1.5 text-center text-xs font-medium text-rose-400"
            >
              <AlertCircle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>{errorMessage}</span>
            </div>
          )}

          {/* Compact Pill Button: Gold-to-Cyan with Dark Text "Acessar →" */}
          <button
            type="submit"
            disabled={isVerifying}
            className="joel-intro-cta mt-9 inline-flex h-[46px] min-w-[168px] items-center justify-center gap-2 rounded-full border border-white/40 bg-gradient-to-r from-[#E3B868] via-[#E5D3A8] to-[#98E2EC] px-7 text-[15px] font-medium text-[#11151C] shadow-[0_0_24px_rgba(227,184,104,0.28),0_0_32px_rgba(125,224,238,0.26)] transition-all duration-200 hover:brightness-105 hover:shadow-[0_0_30px_rgba(227,184,104,0.4),0_0_38px_rgba(125,224,238,0.38)] focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#98E2EC]/70 active:scale-[0.98] disabled:cursor-not-allowed disabled:opacity-60 whitespace-nowrap"
          >
            {isVerifying ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                <span>Verificando...</span>
              </>
            ) : (
              <>
                <span>Acessar</span>
                <ArrowRight className="h-4 w-4" strokeWidth={1.85} aria-hidden="true" />
              </>
            )}
          </button>
        </form>
      </div>

      {/* Discreet Centered Footer */}
      <footer className="joel-intro-footer relative z-10 pt-8 text-center text-[11px] tracking-[0.04em] text-[#6B7280] sm:text-xs">
        Acesso Protegido &nbsp;//&nbsp; Criptografia SHA-256
      </footer>
    </main>
  );
}

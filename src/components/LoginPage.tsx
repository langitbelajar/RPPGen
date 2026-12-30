import { useState, type FormEvent } from 'react';
import {
  AlertCircle,
  ArrowRight,
  Eye,
  EyeOff,
  Loader2,
  Lock,
  ShieldCheck,
} from 'lucide-react';
import loginHeroBg from '../assets/images/langit_belajar_login_hero_1798043669098.jpg';

interface LoginPageProps {
  onLogin: (username: string, password: string) => Promise<void>;
  externalError: string | null;
  onClearExternalError: () => void;
}

export function LoginPage({
  onLogin,
  externalError,
  onClearExternalError,
}: LoginPageProps) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [formError, setFormError] = useState<string | null>(null);

  const displayedError = formError ?? externalError;

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setFormError(null);
    onClearExternalError();

    if (!username.trim() || !password) {
      setFormError('Masukkan username dan password Anda terlebih dahulu.');
      return;
    }

    setIsSubmitting(true);
    try {
      await onLogin(username.trim(), password);
    } catch (err) {
      setFormError(
        err instanceof Error
          ? err.message
          : 'Gagal masuk. Periksa kembali username dan password Anda.',
      );
    } finally {
      setIsSubmitting(false);
    }
  }

  return (
    <div className="relative flex min-h-screen flex-col justify-between overflow-hidden bg-slate-950 px-4 py-8 sm:px-6 sm:py-10">
      {/* Luminous Twilight Sky Backdrop */}
      <div
        aria-hidden="true"
        className="pointer-events-none absolute inset-0 bg-cover bg-center"
        style={{ backgroundImage: `url(${loginHeroBg})` }}
      />
      <div
        aria-hidden="true"
        className="pointer-events-none absolute inset-0 bg-gradient-to-br from-indigo-950/82 via-slate-900/72 to-emerald-950/76"
      />
      <div
        aria-hidden="true"
        className="pointer-events-none absolute -top-24 left-1/2 h-80 w-80 -translate-x-1/2 rounded-full bg-sky-400/20 blur-3xl"
      />

      <div className="relative z-10 mx-auto flex w-full max-w-md flex-1 flex-col justify-center">
        {/* Brand Header */}
        <div className="mb-7 text-center">
          <div className="mx-auto inline-flex items-center justify-center rounded-2xl border border-white/60 bg-white/95 px-6 py-3.5 shadow-xl shadow-slate-950/25 backdrop-blur-md">
            <img
              src="/logo.png"
              alt="Langit Perangkat — Pusat Distribusi Digital Perangkat Pembelajaran"
              data-testid="login-brand-logo"
              className="h-14 w-auto max-w-[270px] object-contain sm:h-16 sm:max-w-[310px]"
            />
          </div>
          <h1 className="sr-only">Langit Perangkat</h1>
          <p className="mt-3 text-sm text-indigo-100/90">
            Studio RPPM &amp; Lembar Kerja Murid (LKM) SMP Fase D siap cetak
          </p>
        </div>

        {/* Frosted Glass Unified Login Card */}
        <main>
          <section
            aria-labelledby="login-card-heading"
            className="rounded-3xl border border-white/55 bg-white/88 p-6 shadow-2xl backdrop-blur-xl sm:p-8"
          >
            <div className="mb-6 flex items-start justify-between gap-4 border-b border-slate-200/80 pb-5">
              <div>
                <p className="text-xs font-semibold text-emerald-700">
                  Akses Terpadu Admin & Guru
                </p>
                <h2
                  id="login-card-heading"
                  className="mt-1 text-lg font-bold text-slate-900"
                >
                  Masuk ke Akun Anda
                </h2>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Sistem otomatis mengarahkan ke Panel Admin atau Studio Guru sesuai akun Anda.
                </p>
              </div>
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-2xl border border-indigo-200/70 bg-indigo-50/90 text-indigo-900">
                <Lock className="h-4 w-4" aria-hidden="true" />
              </div>
            </div>

            {displayedError && (
              <div
                role="alert"
                className="mb-5 flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50/95 px-3.5 py-3 text-sm text-red-800"
              >
                <AlertCircle
                  className="mt-0.5 h-4 w-4 shrink-0 text-red-600"
                  aria-hidden="true"
                />
                <span className="leading-relaxed">{displayedError}</span>
              </div>
            )}

            <form onSubmit={handleSubmit} className="space-y-4" noValidate>
              <div>
                <label
                  htmlFor="login-username"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Username
                </label>
                <input
                  id="login-username"
                  name="username"
                  type="text"
                  autoComplete="username"
                  required
                  value={username}
                  onChange={(e) => {
                    setUsername(e.target.value);
                    if (formError) setFormError(null);
                  }}
                  placeholder="Masukkan username Anda"
                  disabled={isSubmitting}
                  className="block w-full rounded-xl border border-slate-300/90 bg-white/95 px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 transition-colors focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                />
              </div>

              <div>
                <label
                  htmlFor="login-password"
                  className="mb-1.5 block text-sm font-medium text-slate-800"
                >
                  Password
                </label>
                <div className="relative">
                  <input
                    id="login-password"
                    name="password"
                    type={showPassword ? 'text' : 'password'}
                    autoComplete="current-password"
                    required
                    value={password}
                    onChange={(e) => {
                      setPassword(e.target.value);
                      if (formError) setFormError(null);
                    }}
                    placeholder="Masukkan password Anda"
                    disabled={isSubmitting}
                    className="block w-full rounded-xl border border-slate-300/90 bg-white/95 py-2.5 pl-3.5 pr-11 text-sm text-slate-900 placeholder:text-slate-400 transition-colors focus:border-indigo-700 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-700/15 disabled:bg-slate-100"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((prev) => !prev)}
                    aria-label={showPassword ? 'Sembunyikan password' : 'Tampilkan password'}
                    className="absolute inset-y-0 right-0 flex items-center px-3.5 text-slate-500 transition-colors hover:text-indigo-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-700"
                  >
                    {showPassword ? (
                      <EyeOff className="h-4 w-4" aria-hidden="true" />
                    ) : (
                      <Eye className="h-4 w-4" aria-hidden="true" />
                    )}
                  </button>
                </div>
              </div>

              <button
                type="submit"
                disabled={isSubmitting}
                className="mt-2 flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-900 px-4 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-950/20 transition-all hover:bg-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-900 focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-65"
              >
                {isSubmitting ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
                    <span>Memverifikasi Akun...</span>
                  </>
                ) : (
                  <>
                    <span>Masuk</span>
                    <ArrowRight className="h-4 w-4" aria-hidden="true" />
                  </>
                )}
              </button>
            </form>

            <div className="mt-5 flex items-start gap-2.5 rounded-xl border border-emerald-200/70 bg-emerald-50/75 px-3.5 py-3 text-xs leading-relaxed text-slate-700">
              <ShieldCheck
                className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700"
                aria-hidden="true"
              />
              <p>
                Akun dikelola secara terpusat oleh Admin. Satu akun guru hanya aktif pada satu perangkat dalam satu waktu.
              </p>
            </div>
          </section>
        </main>
      </div>

      <footer className="relative z-10 mt-8 text-center text-xs text-indigo-100/80">
        Langit Perangkat · Perangkat pembelajaran mendalam untuk murid SMP Indonesia
      </footer>
    </div>
  );
}

import React, { useState, useEffect } from 'react';
import {
  X,
  Mail,
  Lock,
  User,
  Eye,
  EyeOff,
  LogIn,
  UserPlus,
  AlertCircle,
  CheckCircle2,
  Loader2,
  Workflow,
  KeyRound,
  RefreshCw
} from 'lucide-react';
import {
  supabase,
  isSupabaseConfigured,
  translateSupabaseAuthError
} from '../lib/supabase.js';

export default function AuthModal({
  isOpen,
  initialMode = 'login',
  onClose,
  onAuthSuccess
}) {
  // 'login' | 'signup' | 'forgot' | 'update-password'
  const [mode, setMode] = useState(initialMode);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [nickname, setNickname] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [isResending, setIsResending] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [infoMessage, setInfoMessage] = useState('');

  useEffect(() => {
    if (isOpen) {
      setMode(initialMode);
      setErrorMessage('');
      setInfoMessage('');
      setPassword('');
      setConfirmPassword('');
      setShowPassword(false);
    }
  }, [isOpen, initialMode]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const switchMode = (nextMode) => {
    setMode(nextMode);
    setErrorMessage('');
    setInfoMessage('');
    setConfirmPassword('');
  };

  const getRedirectOrigin = () => {
    if (typeof window !== 'undefined' && window.location?.origin) {
      return window.location.origin;
    }
    return undefined;
  };

  const handleResendConfirmation = async () => {
    setErrorMessage('');
    setInfoMessage('');
    const trimmedEmail = email.trim();
    if (!trimmedEmail) {
      setErrorMessage('인증 메일을 다시 받을 이메일 주소를 먼저 입력해 주세요.');
      return;
    }
    if (!supabase) return;

    setIsResending(true);
    try {
      const { error } = await supabase.auth.resend({
        type: 'signup',
        email: trimmedEmail,
        options: {
          emailRedirectTo: getRedirectOrigin(),
        },
      });
      if (error) {
        setErrorMessage(translateSupabaseAuthError(error));
        return;
      }
      setInfoMessage(
        `${trimmedEmail} 주소로 새 인증 메일을 발송했습니다. 가장 최근에 도착한 메일의 링크를 클릭해 주세요.`
      );
    } catch (err) {
      setErrorMessage(translateSupabaseAuthError(err));
    } finally {
      setIsResending(false);
    }
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    setErrorMessage('');
    setInfoMessage('');

    if (!isSupabaseConfigured || !supabase) {
      setErrorMessage(
        'Supabase 환경변수(VITE_SUPABASE_URL, VITE_SUPABASE_PUBLISHABLE_KEY)가 아직 설정되지 않았습니다. .env 파일에 프로젝트 키를 입력한 뒤 개발 서버를 재시작해 주세요.'
      );
      return;
    }

    const trimmedEmail = email.trim();
    const trimmedNickname = nickname.trim();

    if (mode === 'forgot') {
      if (!trimmedEmail) {
        setErrorMessage('가입하신 이메일 주소를 입력해 주세요.');
        return;
      }
      setIsSubmitting(true);
      try {
        const { error } = await supabase.auth.resetPasswordForEmail(trimmedEmail, {
          redirectTo: getRedirectOrigin(),
        });
        if (error) {
          setErrorMessage(translateSupabaseAuthError(error));
          return;
        }
        setInfoMessage(
          `${trimmedEmail} 주소로 비밀번호 재설정 링크를 보냈습니다. 메일의 링크를 클릭하면 새 비밀번호를 설정하고 바로 로그인할 수 있습니다.`
        );
      } catch (err) {
        setErrorMessage(translateSupabaseAuthError(err));
      } finally {
        setIsSubmitting(false);
      }
      return;
    }

    if (mode === 'update-password') {
      if (password.length < 6) {
        setErrorMessage('새 비밀번호는 6자 이상 입력해 주세요.');
        return;
      }
      if (password !== confirmPassword) {
        setErrorMessage('새 비밀번호와 비밀번호 확인이 일치하지 않습니다.');
        return;
      }
      setIsSubmitting(true);
      try {
        const { data, error } = await supabase.auth.updateUser({ password });
        if (error) {
          setErrorMessage(translateSupabaseAuthError(error));
          return;
        }
        onAuthSuccess?.({ type: 'password-updated', user: data?.user });
        onClose();
      } catch (err) {
        setErrorMessage(translateSupabaseAuthError(err));
      } finally {
        setIsSubmitting(false);
      }
      return;
    }

    if (!trimmedEmail) {
      setErrorMessage('이메일 주소를 입력해 주세요.');
      return;
    }

    if (password.length < 6) {
      setErrorMessage('비밀번호는 6자 이상 입력해 주세요.');
      return;
    }

    if (mode === 'signup') {
      if (!trimmedNickname) {
        setErrorMessage('사용할 닉네임을 입력해 주세요.');
        return;
      }
      if (password !== confirmPassword) {
        setErrorMessage('비밀번호와 비밀번호 확인이 일치하지 않습니다.');
        return;
      }
    }

    setIsSubmitting(true);

    try {
      if (mode === 'login') {
        const { data, error } = await supabase.auth.signInWithPassword({
          email: trimmedEmail,
          password,
        });

        if (error) {
          setErrorMessage(translateSupabaseAuthError(error));
          return;
        }

        if (data?.user) {
          onAuthSuccess?.({ type: 'login', user: data.user });
          onClose();
        }
      } else {
        const { data, error } = await supabase.auth.signUp({
          email: trimmedEmail,
          password,
          options: {
            emailRedirectTo: getRedirectOrigin(),
            data: {
              nickname: trimmedNickname,
            },
          },
        });

        if (error) {
          setErrorMessage(translateSupabaseAuthError(error));
          return;
        }

        if (data?.session && data?.user) {
          onAuthSuccess?.({ type: 'signup', user: data.user });
          onClose();
        } else {
          setInfoMessage(
            `${trimmedEmail} 주소로 인증 메일을 보냈습니다. 가장 최근에 도착한 메일에서 인증 링크를 클릭한 뒤 로그인해 주세요.`
          );
          setPassword('');
          setConfirmPassword('');
        }
      }
    } catch (err) {
      setErrorMessage(translateSupabaseAuthError(err));
    } finally {
      setIsSubmitting(false);
    }
  };

  const modalTitle =
    mode === 'login'
      ? '플로우쉐어 로그인'
      : mode === 'signup'
        ? '플로우쉐어 회원가입'
        : mode === 'forgot'
          ? '비밀번호 재설정'
          : '새 비밀번호 설정';

  const modalSubtitle =
    mode === 'forgot'
      ? '가입한 이메일로 비밀번호 재설정 링크를 보내드립니다'
      : mode === 'update-password'
        ? '사용할 새 비밀번호를 입력해 주세요'
        : 'Supabase 계정으로 안전하게 로그인하세요';

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-2xl max-w-md w-full shadow-2xl border border-slate-200 overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* 모달 헤더 */}
        <div className="px-6 pt-5 pb-4 border-b border-slate-100 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-xl bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-sm">
              {mode === 'forgot' || mode === 'update-password' ? (
                <KeyRound className="w-4 h-4" />
              ) : (
                <Workflow className="w-4 h-4" />
              )}
            </div>
            <div>
              <h3 className="text-base font-extrabold text-slate-900 leading-tight">
                {modalTitle}
              </h3>
              <p className="text-xs text-slate-500">{modalSubtitle}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100 transition-colors"
            aria-label="닫기"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* 로그인 / 회원가입 탭 */}
        {(mode === 'login' || mode === 'signup') && (
          <div className="px-6 pt-4">
            <div className="grid grid-cols-2 p-1 rounded-xl bg-slate-100 border border-slate-200/70">
              <button
                type="button"
                onClick={() => switchMode('login')}
                className={`py-2 rounded-lg text-xs sm:text-sm font-bold transition-all flex items-center justify-center gap-1.5 ${
                  mode === 'login'
                    ? 'bg-white text-blue-700 shadow-sm'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                <LogIn className="w-4 h-4" />
                로그인
              </button>
              <button
                type="button"
                onClick={() => switchMode('signup')}
                className={`py-2 rounded-lg text-xs sm:text-sm font-bold transition-all flex items-center justify-center gap-1.5 ${
                  mode === 'signup'
                    ? 'bg-white text-blue-700 shadow-sm'
                    : 'text-slate-500 hover:text-slate-800'
                }`}
              >
                <UserPlus className="w-4 h-4" />
                회원가입
              </button>
            </div>
          </div>
        )}

        {/* 본문 폼 */}
        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          {!isSupabaseConfigured && (
            <div className="flex items-start gap-2.5 p-3.5 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-900 leading-relaxed">
              <AlertCircle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
              <div>
                <p className="font-bold">Supabase 환경변수가 필요합니다</p>
                <p className="mt-0.5 text-amber-800">
                  프로젝트 루트에 <code className="px-1 py-0.5 rounded bg-amber-100 font-mono">.env</code> 파일을 만들고{' '}
                  <code className="px-1 py-0.5 rounded bg-amber-100 font-mono">VITE_SUPABASE_URL</code>과{' '}
                  <code className="px-1 py-0.5 rounded bg-amber-100 font-mono">VITE_SUPABASE_PUBLISHABLE_KEY</code>를 설정해 주세요.
                </p>
              </div>
            </div>
          )}

          {errorMessage && (
            <div className="flex items-start gap-2 p-3 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-700 font-medium leading-relaxed">
              <AlertCircle className="w-4 h-4 text-rose-500 shrink-0 mt-0.5" />
              <span>{errorMessage}</span>
            </div>
          )}

          {infoMessage && (
            <div className="flex items-start gap-2 p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-xs text-emerald-800 font-medium leading-relaxed">
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
              <span>{infoMessage}</span>
            </div>
          )}

          {mode === 'signup' && (
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5">
                닉네임 *
              </label>
              <div className="relative">
                <User className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  required
                  value={nickname}
                  onChange={(e) => setNickname(e.target.value)}
                  placeholder="커뮤니티에서 사용할 닉네임"
                  autoComplete="nickname"
                  className="w-full pl-10 pr-3.5 py-2.5 rounded-xl border border-slate-300 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
            </div>
          )}

          {mode !== 'update-password' && (
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5">
                이메일 *
              </label>
              <div className="relative">
                <Mail className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="email"
                  required
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder="name@example.com"
                  autoComplete="email"
                  className="w-full pl-10 pr-3.5 py-2.5 rounded-xl border border-slate-300 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
            </div>
          )}

          {mode !== 'forgot' && (
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <label className="block text-xs font-bold text-slate-700">
                  {mode === 'update-password' ? '새 비밀번호 *' : '비밀번호 *'}
                </label>
                {mode === 'login' && (
                  <button
                    type="button"
                    onClick={() => switchMode('forgot')}
                    className="text-[11px] font-semibold text-blue-600 hover:underline"
                  >
                    비밀번호를 잊으셨나요?
                  </button>
                )}
              </div>
              <div className="relative">
                <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type={showPassword ? 'text' : 'password'}
                  required
                  minLength={6}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="6자 이상 입력"
                  autoComplete={mode === 'login' ? 'current-password' : 'new-password'}
                  className="w-full pl-10 pr-10 py-2.5 rounded-xl border border-slate-300 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
                <button
                  type="button"
                  onClick={() => setShowPassword(!showPassword)}
                  className="absolute right-3 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-600"
                  aria-label={showPassword ? '비밀번호 숨기기' : '비밀번호 보기'}
                >
                  {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                </button>
              </div>
            </div>
          )}

          {(mode === 'signup' || mode === 'update-password') && (
            <div>
              <label className="block text-xs font-bold text-slate-700 mb-1.5">
                {mode === 'update-password' ? '새 비밀번호 확인 *' : '비밀번호 확인 *'}
              </label>
              <div className="relative">
                <Lock className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type={showPassword ? 'text' : 'password'}
                  required
                  minLength={6}
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  placeholder="비밀번호를 한 번 더 입력"
                  autoComplete="new-password"
                  className="w-full pl-10 pr-3.5 py-2.5 rounded-xl border border-slate-300 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
            </div>
          )}

          <button
            type="submit"
            disabled={isSubmitting}
            className="w-full py-3 rounded-xl bg-blue-600 hover:bg-blue-700 disabled:opacity-60 disabled:cursor-not-allowed text-white text-sm font-bold shadow-sm transition-all flex items-center justify-center gap-2"
          >
            {isSubmitting ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                처리 중...
              </>
            ) : mode === 'login' ? (
              <>
                <LogIn className="w-4 h-4" />
                이메일로 로그인
              </>
            ) : mode === 'signup' ? (
              <>
                <UserPlus className="w-4 h-4" />
                무료 회원가입
              </>
            ) : mode === 'forgot' ? (
              <>
                <KeyRound className="w-4 h-4" />
                비밀번호 재설정 메일 보내기
              </>
            ) : (
              <>
                <CheckCircle2 className="w-4 h-4" />
                새 비밀번호 저장하기
              </>
            )}
          </button>

          {mode === 'login' && (
            <div className="pt-1 flex items-center justify-center">
              <button
                type="button"
                disabled={isResending}
                onClick={handleResendConfirmation}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-500 hover:text-blue-600 transition-colors disabled:opacity-50"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${isResending ? 'animate-spin' : ''}`} />
                인증 메일이 만료되었나요? 인증 메일 다시 보내기
              </button>
            </div>
          )}

          <p className="text-center text-xs text-slate-500 pt-1">
            {mode === 'login' ? (
              <>
                아직 계정이 없으신가요?{' '}
                <button
                  type="button"
                  onClick={() => switchMode('signup')}
                  className="font-bold text-blue-600 hover:underline"
                >
                  회원가입하기
                </button>
              </>
            ) : mode === 'signup' ? (
              <>
                이미 계정이 있으신가요?{' '}
                <button
                  type="button"
                  onClick={() => switchMode('login')}
                  className="font-bold text-blue-600 hover:underline"
                >
                  로그인하기
                </button>
              </>
            ) : mode === 'forgot' ? (
              <>
                비밀번호가 기억나셨나요?{' '}
                <button
                  type="button"
                  onClick={() => switchMode('login')}
                  className="font-bold text-blue-600 hover:underline"
                >
                  로그인으로 돌아가기
                </button>
              </>
            ) : null}
          </p>
        </form>
      </div>
    </div>
  );
}

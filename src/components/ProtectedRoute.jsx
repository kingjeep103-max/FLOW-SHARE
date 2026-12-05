import React from 'react';
import { Lock, LogIn, UserPlus, ArrowLeft, Loader2, ShieldCheck } from 'lucide-react';
import { useAuth } from '../context/AuthContext.jsx';

export default function ProtectedRoute({
  children,
  title = '로그인이 필요한 페이지입니다',
  description = '회원 전용 페이지에 접근하려면 Supabase 계정으로 로그인해 주세요. 로그인 후 바로 이 화면으로 돌아옵니다.',
  onRequireAuth,
  onGoHome,
}) {
  const { isAuthenticated, isLoading } = useAuth();

  if (isLoading) {
    return (
      <main className="max-w-3xl mx-auto px-4 sm:px-6 py-20">
        <div className="bg-white rounded-2xl border border-slate-200 p-12 text-center shadow-sm">
          <Loader2 className="w-8 h-8 text-blue-600 animate-spin mx-auto mb-3" />
          <p className="text-sm font-semibold text-slate-700">인증 상태를 확인하고 있습니다...</p>
        </div>
      </main>
    );
  }

  if (!isAuthenticated) {
    return (
      <main className="max-w-2xl mx-auto px-4 sm:px-6 py-16 sm:py-24">
        <div className="bg-white rounded-3xl border border-slate-200/90 shadow-sm p-8 sm:p-10 text-center">
          <div className="w-14 h-14 rounded-2xl bg-blue-50 border border-blue-200/70 text-blue-600 flex items-center justify-center mx-auto mb-5">
            <Lock className="w-7 h-7" />
          </div>

          <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-slate-100 text-slate-600 text-xs font-bold mb-3">
            <ShieldCheck className="w-3.5 h-3.5 text-blue-600" />
            Protected Route · 회원 전용
          </div>

          <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900 mb-2.5">
            {title}
          </h1>
          <p className="text-sm text-slate-600 leading-relaxed max-w-md mx-auto mb-7">
            {description}
          </p>

          <div className="flex flex-col sm:flex-row items-center justify-center gap-3">
            <button
              type="button"
              onClick={() => onRequireAuth?.('login')}
              className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-bold shadow-sm transition-colors"
            >
              <LogIn className="w-4 h-4" />
              로그인하기
            </button>
            <button
              type="button"
              onClick={() => onRequireAuth?.('signup')}
              className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-bold transition-colors"
            >
              <UserPlus className="w-4 h-4 text-blue-600" />
              무료 회원가입
            </button>
          </div>

          {onGoHome && (
            <button
              type="button"
              onClick={onGoHome}
              className="mt-6 inline-flex items-center gap-1.5 text-xs font-semibold text-slate-500 hover:text-slate-800 transition-colors"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              홈으로 돌아가기
            </button>
          )}
        </div>
      </main>
    );
  }

  return children;
}

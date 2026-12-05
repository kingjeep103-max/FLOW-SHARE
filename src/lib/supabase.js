import { createClient } from '@supabase/supabase-js';

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL?.trim();
const supabaseKey =
  import.meta.env.VITE_SUPABASE_PUBLISHABLE_KEY?.trim() ||
  import.meta.env.VITE_SUPABASE_ANON_KEY?.trim();

export const isSupabaseConfigured = Boolean(supabaseUrl && supabaseKey);

export const supabase = isSupabaseConfigured
  ? createClient(supabaseUrl, supabaseKey, {
      auth: {
        persistSession: true,
        autoRefreshToken: true,
        detectSessionInUrl: true,
      },
    })
  : null;

export function getUserDisplayName(user) {
  if (!user) return '';
  return (
    user.user_metadata?.nickname?.trim() ||
    user.user_metadata?.full_name?.trim() ||
    user.email?.split('@')[0] ||
    '사용자'
  );
}

export function translateSupabaseAuthError(error) {
  const message = (error?.message || '').toLowerCase();

  if (message.includes('invalid login credentials')) {
    return '이메일 또는 비밀번호가 올바르지 않습니다.';
  }
  if (message.includes('email not confirmed')) {
    return '이메일 인증이 아직 완료되지 않았습니다. 받은편지함의 인증 링크를 먼저 클릭해 주세요.';
  }
  if (message.includes('user already registered') || message.includes('already been registered')) {
    return '이미 가입된 이메일 주소입니다. 로그인을 시도해 주세요.';
  }
  if (message.includes('password should be at least')) {
    return '비밀번호는 최소 6자 이상 입력해 주세요.';
  }
  if (message.includes('unable to validate email address') || message.includes('invalid format')) {
    return '올바른 이메일 주소 형식이 아닙니다.';
  }
  if (message.includes('rate limit') || message.includes('too many requests')) {
    return '요청이 너무 많습니다. 잠시 후 다시 시도해 주세요.';
  }
  if (message.includes('network') || message.includes('fetch')) {
    return 'Supabase 서버와 통신할 수 없습니다. 인터넷 연결과 프로젝트 URL을 확인해 주세요.';
  }

  return error?.message || '인증 처리 중 오류가 발생했습니다. 다시 시도해 주세요.';
}

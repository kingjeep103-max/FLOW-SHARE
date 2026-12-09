import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  ShieldCheck,
  ShieldAlert,
  Users,
  Layers,
  MessageSquare,
  Mail,
  Plus,
  Pencil,
  Trash2,
  RefreshCw,
  Search,
  Eye,
  EyeOff,
  Check,
  Copy,
  Download,
  ExternalLink,
  X,
  Loader2,
  ArrowLeft,
  UserCog
} from 'lucide-react';
import ProtectedRoute from './ProtectedRoute.jsx';
import { useAuth } from '../context/AuthContext.jsx';
import { supabase } from '../lib/supabase.js';

const ADMIN_CATEGORIES = [
  '엑셀/문서',
  '웹/크롤링',
  '파일/폴더 정리',
  '이미지 처리',
  '이메일/메신저',
  '로컬컴퓨터 자동화'
];

const EMPTY_FLOW_FORM = {
  id: null,
  title: '',
  summary: '',
  category: '엑셀/문서',
  difficulty: '입문',
  author: '',
  actionTagsText: '',
  prerequisites: '',
  stepsGuideText: '',
  variablesGuide: '',
  robinScript: '',
  isPublished: true
};

export default function AdminPage({
  onRequireAuth,
  onGoHome,
  onFlowsChanged,
  onOpenMemberMyPage,
  showToast
}) {
  const { user, isAdmin, isProfileLoading, displayName, refreshProfile } = useAuth();

  const [activeTab, setActiveTab] = useState('flows'); // 'flows' | 'profiles' | 'comments' | 'waitlist'
  const [loadingData, setLoadingData] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');
  const [searchQuery, setSearchQuery] = useState('');

  const [adminFlows, setAdminFlows] = useState([]);
  const [profiles, setProfiles] = useState([]);
  const [comments, setComments] = useState([]);
  const [waitlist, setWaitlist] = useState([]);

  const [editorOpen, setEditorOpen] = useState(false);
  const [flowForm, setFlowForm] = useState(EMPTY_FLOW_FORM);
  const [savingFlow, setSavingFlow] = useState(false);
  const [sqlCopied, setSqlCopied] = useState(false);

  const loadAdminData = useCallback(async () => {
    if (!supabase || !isAdmin) return;
    setLoadingData(true);
    setErrorMsg('');

    try {
      const [flowsRes, profilesRes, commentsRes, waitlistRes] = await Promise.all([
        supabase
          .from('flows')
          .select('*')
          .order('created_at', { ascending: false }),
        supabase
          .from('profiles')
          .select('id, email, nickname, role, created_at')
          .order('created_at', { ascending: false }),
        supabase
          .from('flow_comments')
          .select('id, flow_id, author, content, created_at')
          .order('created_at', { ascending: false }),
        supabase
          .from('ai_waitlist')
          .select('id, email, idea, created_at')
          .order('created_at', { ascending: false })
      ]);

      const firstError =
        flowsRes.error || profilesRes.error || commentsRes.error || waitlistRes.error;
      if (firstError) {
        setErrorMsg(firstError.message || '관리자 데이터를 불러오지 못했습니다.');
      }

      setAdminFlows(flowsRes.data || []);
      setProfiles(profilesRes.data || []);
      setComments(commentsRes.data || []);
      setWaitlist(waitlistRes.data || []);
    } catch (err) {
      setErrorMsg(err?.message || '데이터 조회 중 오류가 발생했습니다.');
    } finally {
      setLoadingData(false);
    }
  }, [isAdmin]);

  useEffect(() => {
    if (isAdmin) {
      loadAdminData();
    }
  }, [isAdmin, loadAdminData]);

  const flowTitleById = useMemo(() => {
    const map = {};
    adminFlows.forEach((f) => {
      map[f.id] = f.title;
    });
    return map;
  }, [adminFlows]);

  const publishedCount = useMemo(
    () => adminFlows.filter((f) => f.is_published).length,
    [adminFlows]
  );
  const adminCount = useMemo(
    () => profiles.filter((p) => p.role === 'admin').length,
    [profiles]
  );

  const q = searchQuery.trim().toLowerCase();

  const filteredFlows = useMemo(() => {
    if (!q) return adminFlows;
    return adminFlows.filter(
      (f) =>
        f.title.toLowerCase().includes(q) ||
        f.category.toLowerCase().includes(q) ||
        f.author.toLowerCase().includes(q)
    );
  }, [adminFlows, q]);

  const filteredProfiles = useMemo(() => {
    if (!q) return profiles;
    return profiles.filter(
      (p) =>
        p.email.toLowerCase().includes(q) ||
        (p.nickname || '').toLowerCase().includes(q) ||
        p.role.toLowerCase().includes(q)
    );
  }, [profiles, q]);

  const filteredComments = useMemo(() => {
    if (!q) return comments;
    return comments.filter(
      (c) =>
        c.author.toLowerCase().includes(q) ||
        c.content.toLowerCase().includes(q) ||
        (flowTitleById[c.flow_id] || '').toLowerCase().includes(q)
    );
  }, [comments, q, flowTitleById]);

  const filteredWaitlist = useMemo(() => {
    if (!q) return waitlist;
    return waitlist.filter(
      (w) =>
        w.email.toLowerCase().includes(q) ||
        (w.idea || '').toLowerCase().includes(q)
    );
  }, [waitlist, q]);

  // === 프로세스 CRUD ===
  const openCreateModal = () => {
    setFlowForm({
      ...EMPTY_FLOW_FORM,
      author: displayName || '관리자'
    });
    setEditorOpen(true);
  };

  const openEditModal = (flow) => {
    setFlowForm({
      id: flow.id,
      title: flow.title || '',
      summary: flow.summary || '',
      category: flow.category || '엑셀/문서',
      difficulty: flow.difficulty || '입문',
      author: flow.author || '',
      actionTagsText: Array.isArray(flow.action_tags) ? flow.action_tags.join(', ') : '',
      prerequisites: flow.prerequisites || '',
      stepsGuideText: Array.isArray(flow.steps_guide) ? flow.steps_guide.join('\n') : '',
      variablesGuide: flow.variables_guide || '',
      robinScript: flow.robin_script || '',
      isPublished: Boolean(flow.is_published)
    });
    setEditorOpen(true);
  };

  const handleSaveFlow = async (e) => {
    e.preventDefault();
    if (!supabase || !flowForm.title.trim() || !flowForm.robinScript.trim()) return;

    setSavingFlow(true);
    try {
      const payload = {
        title: flowForm.title.trim(),
        summary: flowForm.summary.trim() || '관리자가 등록한 실무 자동화 프로세스입니다.',
        category: flowForm.category,
        difficulty: flowForm.difficulty,
        author: flowForm.author.trim() || displayName || '관리자',
        action_tags: flowForm.actionTagsText
          .split(',')
          .map((t) => t.trim())
          .filter(Boolean),
        prerequisites: flowForm.prerequisites.trim() || '별도 사전 준비물이 없습니다.',
        steps_guide: flowForm.stepsGuideText
          .split('\n')
          .map((s) => s.trim())
          .filter(Boolean),
        variables_guide:
          flowForm.variablesGuide.trim() || '코드 상단 변수 경로를 본인 환경에 맞게 확인하세요.',
        robin_script: flowForm.robinScript.trim(),
        is_published: flowForm.isPublished,
        updated_at: new Date().toISOString()
      };

      if (flowForm.id) {
        const { error } = await supabase
          .from('flows')
          .update(payload)
          .eq('id', flowForm.id);
        if (error) throw error;
        showToast?.('프로세스가 수정되었습니다.');
      } else {
        const { error } = await supabase.from('flows').insert({
          ...payload,
          author_id: user?.id || null
        });
        if (error) throw error;
        showToast?.('새 프로세스가 Supabase DB에 등록되었습니다.');
      }

      setEditorOpen(false);
      await loadAdminData();
      onFlowsChanged?.();
    } catch (err) {
      showToast?.(`저장 실패: ${err?.message || '권한을 확인해 주세요.'}`);
    } finally {
      setSavingFlow(false);
    }
  };

  const handleTogglePublished = async (flow) => {
    if (!supabase) return;
    const nextState = !flow.is_published;
    const { error } = await supabase
      .from('flows')
      .update({ is_published: nextState, updated_at: new Date().toISOString() })
      .eq('id', flow.id);

    if (error) {
      showToast?.(`상태 변경 실패: ${error.message}`);
      return;
    }

    setAdminFlows((prev) =>
      prev.map((item) =>
        item.id === flow.id ? { ...item, is_published: nextState } : item
      )
    );
    showToast?.(nextState ? '프로세스를 공개로 전환했습니다.' : '프로세스를 비공개로 전환했습니다.');
    onFlowsChanged?.();
  };

  const handleDeleteFlow = async (flow) => {
    if (!supabase) return;
    if (!window.confirm(`"${flow.title}" 프로세스를 삭제하시겠습니까? 연결된 댓글도 함께 삭제됩니다.`)) {
      return;
    }
    const { error } = await supabase.from('flows').delete().eq('id', flow.id);
    if (error) {
      showToast?.(`삭제 실패: ${error.message}`);
      return;
    }
    setAdminFlows((prev) => prev.filter((item) => item.id !== flow.id));
    setComments((prev) => prev.filter((c) => c.flow_id !== flow.id));
    showToast?.('프로세스가 삭제되었습니다.');
    onFlowsChanged?.();
  };

  // === 회원 역할 관리 ===
  const handleToggleUserRole = async (targetProfile) => {
    if (!supabase) return;
    const nextRole = targetProfile.role === 'admin' ? 'member' : 'admin';

    if (targetProfile.id === user?.id && nextRole === 'member' && adminCount <= 1) {
      showToast?.('마지막 관리자 계정은 일반 회원으로 변경할 수 없습니다.');
      return;
    }

    const { error } = await supabase
      .from('profiles')
      .update({ role: nextRole })
      .eq('id', targetProfile.id);

    if (error) {
      showToast?.(`역할 변경 실패: ${error.message}`);
      return;
    }

    setProfiles((prev) =>
      prev.map((p) => (p.id === targetProfile.id ? { ...p, role: nextRole } : p))
    );
    showToast?.(
      `${targetProfile.nickname || targetProfile.email}님의 역할을 ${nextRole === 'admin' ? '관리자' : '일반 회원'}로 변경했습니다.`
    );
    if (targetProfile.id === user?.id) {
      refreshProfile();
    }
  };

  // === 댓글 삭제 ===
  const handleDeleteComment = async (comment) => {
    if (!supabase) return;
    if (!window.confirm('이 댓글을 영구 삭제하시겠습니까?')) return;
    const { error } = await supabase.from('flow_comments').delete().eq('id', comment.id);
    if (error) {
      showToast?.(`댓글 삭제 실패: ${error.message}`);
      return;
    }
    setComments((prev) => prev.filter((c) => c.id !== comment.id));
    showToast?.('댓글이 삭제되었습니다.');
    onFlowsChanged?.();
  };

  // === AI 대기자 삭제 & CSV 내보내기 ===
  const handleDeleteWaitlist = async (item) => {
    if (!supabase) return;
    const { error } = await supabase.from('ai_waitlist').delete().eq('id', item.id);
    if (error) {
      showToast?.(`삭제 실패: ${error.message}`);
      return;
    }
    setWaitlist((prev) => prev.filter((w) => w.id !== item.id));
    showToast?.('대기자 목록에서 삭제했습니다.');
  };

  const handleExportWaitlistCsv = () => {
    if (waitlist.length === 0) {
      showToast?.('내보낼 대기자 데이터가 없습니다.');
      return;
    }
    const header = ['이메일', '요청 자동화 아이디어', '신청일'];
    const rows = waitlist.map((w) => [
      `"${(w.email || '').replace(/"/g, '""')}"`,
      `"${(w.idea || '').replace(/"/g, '""')}"`,
      `"${new Date(w.created_at).toLocaleString('ko-KR')}"`
    ]);
    const csv = '\uFEFF' + [header.join(','), ...rows.map((r) => r.join(','))].join('\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `flowshare-ai-waitlist-${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    URL.revokeObjectURL(url);
    showToast?.('CSV 파일 다운로드를 시작했습니다.');
  };

  const promoteSql = `UPDATE public.profiles SET role = 'admin' WHERE email = '${user?.email || 'your-email@example.com'}';`;

  const handleCopySql = async () => {
    try {
      await navigator.clipboard.writeText(promoteSql);
      setSqlCopied(true);
      showToast?.('관리자 권한 부여 SQL이 복사되었습니다.');
      setTimeout(() => setSqlCopied(false), 2500);
    } catch {
      showToast?.('클립보드 복사에 실패했습니다.');
    }
  };

  return (
    <ProtectedRoute
      title="관리자 페이지는 로그인 후 접근할 수 있습니다"
      description="플로우쉐어 관리자 대시보드에 접속하려면 먼저 Supabase 계정으로 로그인해 주세요."
      onRequireAuth={onRequireAuth}
      onGoHome={onGoHome}
    >
      {isProfileLoading ? (
        <main className="max-w-3xl mx-auto px-4 sm:px-6 py-20">
          <div className="bg-white rounded-2xl border border-slate-200 p-12 text-center shadow-sm">
            <Loader2 className="w-8 h-8 text-indigo-600 animate-spin mx-auto mb-3" />
            <p className="text-sm font-semibold text-slate-700">관리자 권한을 확인하고 있습니다...</p>
          </div>
        </main>
      ) : !isAdmin ? (
        /* 로그인했지만 아직 일반 회원(member)인 경우 */
        <main className="max-w-2xl mx-auto px-4 sm:px-6 py-16">
          <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-7 sm:p-10">
            <div className="w-14 h-14 rounded-2xl bg-amber-50 border border-amber-200 text-amber-600 flex items-center justify-center mx-auto mb-5">
              <ShieldAlert className="w-7 h-7" />
            </div>
            <div className="text-center">
              <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-amber-50 text-amber-800 border border-amber-200 text-xs font-bold mb-3">
                관리자 권한 필요 (현재: 일반 회원)
              </span>
              <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900 mb-2">
                관리자 계정이 아닙니다
              </h1>
              <p className="text-sm text-slate-600 leading-relaxed mb-6">
                현재 로그인된 계정(<strong className="text-slate-900">{user?.email}</strong>)에는{' '}
                <code className="px-1.5 py-0.5 rounded bg-slate-100 text-xs font-mono">admin</code> 권한이 없습니다.
                서비스 운영자이시라면 Supabase SQL Editor에서 아래 한 줄을 실행해 관리자 권한을 부여하세요.
              </p>
            </div>

            <div className="bg-slate-900 rounded-2xl p-4 border border-slate-800 mb-5">
              <div className="flex items-center justify-between gap-2 mb-2">
                <span className="text-[11px] font-bold uppercase tracking-wider text-slate-400">
                  Supabase SQL Editor 실행 구문
                </span>
                <button
                  type="button"
                  onClick={handleCopySql}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-800 hover:bg-slate-700 text-xs font-semibold text-blue-300"
                >
                  {sqlCopied ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                  {sqlCopied ? '복사됨' : 'SQL 복사'}
                </button>
              </div>
              <pre className="text-xs font-mono text-emerald-300 whitespace-pre-wrap break-all">
                {promoteSql}
              </pre>
            </div>

            <div className="flex flex-col sm:flex-row items-center justify-center gap-3">
              <a
                href="https://supabase.com/dashboard/project/xftfqxobizoafktutkig/sql/new"
                target="_blank"
                rel="noopener noreferrer"
                className="w-full sm:w-auto inline-flex items-center justify-center gap-1.5 px-5 py-2.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-sm font-semibold"
              >
                <ExternalLink className="w-4 h-4" />
                Supabase SQL Editor 열기
              </a>
              <button
                type="button"
                onClick={async () => {
                  const updated = await refreshProfile();
                  if (updated?.role === 'admin') {
                    showToast?.('관리자 권한이 확인되었습니다!');
                  } else {
                    showToast?.('아직 일반 회원 권한입니다. SQL 실행 후 다시 눌러주세요.');
                  }
                }}
                className="w-full sm:w-auto inline-flex items-center justify-center gap-1.5 px-5 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold"
              >
                <RefreshCw className="w-4 h-4" />
                권한 다시 확인
              </button>
            </div>

            <div className="mt-6 text-center">
              <button
                type="button"
                onClick={onGoHome}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-500 hover:text-slate-800"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                홈으로 돌아가기
              </button>
            </div>
          </div>
        </main>
      ) : (
        /* 관리자 대시보드 본문 */
        <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 sm:py-12 space-y-6">
          {/* 상단 헤더 */}
          <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
            <div>
              <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-indigo-50 border border-indigo-200 text-indigo-700 text-xs font-bold mb-2.5">
                <ShieldCheck className="w-3.5 h-3.5" />
                Supabase Admin Dashboard · RLS 보호됨
              </div>
              <h1 className="text-2xl sm:text-3xl font-extrabold text-slate-900">
                플로우쉐어 관리자 페이지
              </h1>
              <p className="text-sm text-slate-600 mt-1">
                프로세스 레시피, 회원 권한, 댓글, AI 빌더 사전 알림 신청자를 Supabase DB와 실시간으로 관리합니다.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                onClick={loadAdminData}
                disabled={loadingData}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-semibold transition-colors"
              >
                <RefreshCw className={`w-4 h-4 ${loadingData ? 'animate-spin' : ''}`} />
                새로고침
              </button>
              <button
                type="button"
                onClick={openCreateModal}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold shadow-sm transition-colors"
              >
                <Plus className="w-4 h-4" />
                새 프로세스 등록
              </button>
            </div>
          </div>

          {errorMsg && (
            <div className="p-4 rounded-2xl bg-rose-50 border border-rose-200 text-sm text-rose-700 font-medium">
              {errorMsg}
            </div>
          )}

          {/* KPI 4단 요약 카드 */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold text-slate-500">전체 프로세스</span>
                <Layers className="w-4 h-4 text-blue-600" />
              </div>
              <p className="text-2xl font-extrabold text-slate-900">{adminFlows.length}</p>
              <p className="text-xs text-slate-500 mt-1">
                공개 {publishedCount} · 비공개 {adminFlows.length - publishedCount}
              </p>
            </div>

            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold text-slate-500">가입 회원</span>
                <Users className="w-4 h-4 text-indigo-600" />
              </div>
              <p className="text-2xl font-extrabold text-slate-900">{profiles.length}</p>
              <p className="text-xs text-slate-500 mt-1">관리자 {adminCount}명 포함</p>
            </div>

            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold text-slate-500">누적 댓글</span>
                <MessageSquare className="w-4 h-4 text-emerald-600" />
              </div>
              <p className="text-2xl font-extrabold text-slate-900">{comments.length}</p>
              <p className="text-xs text-slate-500 mt-1">실시간 커뮤니티 피드백</p>
            </div>

            <div className="bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold text-slate-500">AI 빌더 대기자</span>
                <Mail className="w-4 h-4 text-amber-600" />
              </div>
              <p className="text-2xl font-extrabold text-slate-900">{waitlist.length}</p>
              <p className="text-xs text-slate-500 mt-1">출시 알림 신청 이메일</p>
            </div>
          </div>

          {/* 탭 및 검색 바 */}
          <div className="bg-white rounded-2xl border border-slate-200/80 shadow-sm p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
            <div className="flex flex-wrap items-center gap-1.5">
              {[
                { id: 'flows', label: '프로세스 관리', count: adminFlows.length, icon: Layers },
                { id: 'profiles', label: '회원·권한 관리', count: profiles.length, icon: Users },
                { id: 'comments', label: '댓글 관리', count: comments.length, icon: MessageSquare },
                { id: 'waitlist', label: 'AI 대기자', count: waitlist.length, icon: Mail }
              ].map((tab) => {
                const Icon = tab.icon;
                const active = activeTab === tab.id;
                return (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => {
                      setActiveTab(tab.id);
                      setSearchQuery('');
                    }}
                    className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-bold transition-colors ${
                      active
                        ? 'bg-blue-600 text-white shadow-sm'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                    }`}
                  >
                    <Icon className="w-4 h-4" />
                    <span>{tab.label}</span>
                    <span
                      className={`px-1.5 py-0.5 rounded-full text-[10px] ${
                        active ? 'bg-white/20 text-white' : 'bg-white text-slate-600'
                      }`}
                    >
                      {tab.count}
                    </span>
                  </button>
                );
              })}
            </div>

            <div className="flex items-center gap-2">
              <div className="relative flex-1 lg:w-64">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="현재 탭 검색..."
                  className="w-full pl-9 pr-3 py-2 rounded-xl border border-slate-300 bg-slate-50 focus:bg-white text-xs sm:text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
              {activeTab === 'waitlist' && (
                <button
                  type="button"
                  onClick={handleExportWaitlistCsv}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shrink-0"
                >
                  <Download className="w-3.5 h-3.5" />
                  CSV 다운로드
                </button>
              )}
            </div>
          </div>

          {/* 탭 본문 */}
          <div className="bg-white rounded-2xl border border-slate-200/80 shadow-sm overflow-hidden">
            {loadingData ? (
              <div className="p-16 text-center">
                <Loader2 className="w-7 h-7 text-blue-600 animate-spin mx-auto mb-2.5" />
                <p className="text-sm text-slate-500 font-medium">Supabase 데이터를 불러오는 중...</p>
              </div>
            ) : activeTab === 'flows' ? (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-bold text-slate-500 uppercase">
                      <th className="py-3.5 px-4">프로세스</th>
                      <th className="py-3.5 px-4">카테고리 / 난이도</th>
                      <th className="py-3.5 px-4">작성자</th>
                      <th className="py-3.5 px-4">통계</th>
                      <th className="py-3.5 px-4">공개 상태</th>
                      <th className="py-3.5 px-4 text-right">관리</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredFlows.length === 0 ? (
                      <tr>
                        <td colSpan={6} className="py-12 text-center text-slate-500 text-sm">
                          표시할 프로세스가 없습니다.
                        </td>
                      </tr>
                    ) : (
                      filteredFlows.map((flow) => (
                        <tr key={flow.id} className="hover:bg-slate-50/70 transition-colors">
                          <td className="py-3.5 px-4 max-w-sm">
                            <p className="font-bold text-slate-900 truncate">{flow.title}</p>
                            <p className="text-xs text-slate-500 truncate mt-0.5">{flow.summary}</p>
                          </td>
                          <td className="py-3.5 px-4 whitespace-nowrap">
                            <span className="px-2 py-0.5 rounded-md bg-slate-100 text-slate-700 text-xs font-semibold mr-1.5">
                              {flow.category}
                            </span>
                            <span className="px-2 py-0.5 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                              {flow.difficulty}
                            </span>
                          </td>
                          <td className="py-3.5 px-4 text-xs text-slate-600 whitespace-nowrap">
                            {flow.author}
                            <div className="text-[11px] text-slate-400">
                              {new Date(flow.created_at).toLocaleDateString('ko-KR')}
                            </div>
                          </td>
                          <td className="py-3.5 px-4 text-xs text-slate-600 whitespace-nowrap">
                            복사 {flow.copy_count} · ♥ {flow.like_count}
                          </td>
                          <td className="py-3.5 px-4 whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleTogglePublished(flow)}
                              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-bold transition-colors ${
                                flow.is_published
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100'
                                  : 'bg-slate-100 text-slate-600 border border-slate-200 hover:bg-slate-200'
                              }`}
                            >
                              {flow.is_published ? (
                                <>
                                  <Eye className="w-3.5 h-3.5" /> 공개중
                                </>
                              ) : (
                                <>
                                  <EyeOff className="w-3.5 h-3.5" /> 비공개
                                </>
                              )}
                            </button>
                          </td>
                          <td className="py-3.5 px-4 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => openEditModal(flow)}
                                className="p-2 rounded-lg text-slate-500 hover:text-blue-600 hover:bg-blue-50 transition-colors"
                                title="수정"
                              >
                                <Pencil className="w-4 h-4" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteFlow(flow)}
                                className="p-2 rounded-lg text-slate-500 hover:text-rose-600 hover:bg-rose-50 transition-colors"
                                title="삭제"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            ) : activeTab === 'profiles' ? (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-bold text-slate-500 uppercase">
                      <th className="py-3.5 px-4">회원</th>
                      <th className="py-3.5 px-4">이메일</th>
                      <th className="py-3.5 px-4">가입일</th>
                      <th className="py-3.5 px-4">역할</th>
                      <th className="py-3.5 px-4 text-right">권한 변경</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredProfiles.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="py-12 text-center text-slate-500">
                          가입된 회원이 없습니다.
                        </td>
                      </tr>
                    ) : (
                      filteredProfiles.map((p) => (
                        <tr
                          key={p.id}
                          onClick={() => onOpenMemberMyPage?.(p)}
                          className="hover:bg-blue-50/50 transition-colors cursor-pointer group"
                          title={`${p.nickname || p.email}님의 마이페이지로 이동`}
                        >
                          <td className="py-3.5 px-4 font-bold text-slate-900 group-hover:text-blue-700 transition-colors">
                            <span className="inline-flex items-center gap-1.5">
                              <span>{p.nickname || '미설정'}</span>
                              {p.id === user?.id && (
                                <span className="px-1.5 py-0.5 rounded bg-blue-50 text-blue-700 text-[10px] font-bold">
                                  나
                                </span>
                              )}
                              <span className="text-[11px] font-semibold text-blue-500 opacity-0 group-hover:opacity-100 transition-opacity">
                                마이페이지 →
                              </span>
                            </span>
                          </td>
                          <td className="py-3.5 px-4 text-xs text-slate-600">{p.email}</td>
                          <td className="py-3.5 px-4 text-xs text-slate-500">
                            {new Date(p.created_at).toLocaleDateString('ko-KR')}
                          </td>
                          <td className="py-3.5 px-4">
                            <span
                              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-bold ${
                                p.role === 'admin'
                                  ? 'bg-indigo-50 text-indigo-700 border border-indigo-200'
                                  : 'bg-slate-100 text-slate-600'
                              }`}
                            >
                              {p.role === 'admin' ? '관리자 (admin)' : '일반 회원'}
                            </span>
                          </td>
                          <td className="py-3.5 px-4 text-right">
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                handleToggleUserRole(p);
                              }}
                              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700"
                            >
                              <UserCog className="w-3.5 h-3.5" />
                              {p.role === 'admin' ? '일반 회원으로 전환' : '관리자로 승격'}
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            ) : activeTab === 'comments' ? (
              <div className="divide-y divide-slate-100">
                {filteredComments.length === 0 ? (
                  <div className="p-12 text-center text-sm text-slate-500">
                    등록된 댓글이 없습니다.
                  </div>
                ) : (
                  filteredComments.map((c) => (
                    <div
                      key={c.id}
                      className="p-4 sm:px-6 flex items-start justify-between gap-4 hover:bg-slate-50/70"
                    >
                      <div className="min-w-0">
                        <div className="flex flex-wrap items-center gap-2 text-xs mb-1">
                          <span className="font-bold text-slate-900">{c.author}</span>
                          <span className="text-slate-300">·</span>
                          <span className="text-blue-600 font-semibold truncate max-w-xs">
                            {flowTitleById[c.flow_id] || '삭제된 프로세스'}
                          </span>
                          <span className="text-slate-400">
                            {new Date(c.created_at).toLocaleString('ko-KR')}
                          </span>
                        </div>
                        <p className="text-sm text-slate-700 leading-relaxed">{c.content}</p>
                      </div>
                      <button
                        type="button"
                        onClick={() => handleDeleteComment(c)}
                        className="p-2 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 shrink-0"
                        title="댓글 삭제"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  ))
                )}
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-bold text-slate-500 uppercase">
                      <th className="py-3.5 px-4">이메일</th>
                      <th className="py-3.5 px-4">희망 자동화 업무</th>
                      <th className="py-3.5 px-4">신청일시</th>
                      <th className="py-3.5 px-4 text-right">관리</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredWaitlist.length === 0 ? (
                      <tr>
                        <td colSpan={4} className="py-12 text-center text-slate-500">
                          아직 AI 빌더 사전 알림 신청자가 없습니다.
                        </td>
                      </tr>
                    ) : (
                      filteredWaitlist.map((w) => (
                        <tr key={w.id} className="hover:bg-slate-50/70">
                          <td className="py-3.5 px-4 font-semibold text-slate-900">{w.email}</td>
                          <td className="py-3.5 px-4 text-xs text-slate-600">
                            {w.idea || <span className="text-slate-400">미입력</span>}
                          </td>
                          <td className="py-3.5 px-4 text-xs text-slate-500 whitespace-nowrap">
                            {new Date(w.created_at).toLocaleString('ko-KR')}
                          </td>
                          <td className="py-3.5 px-4 text-right">
                            <button
                              type="button"
                              onClick={() => handleDeleteWaitlist(w)}
                              className="p-2 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50"
                              title="삭제"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* 프로세스 등록 / 수정 모달 */}
          {editorOpen && (
            <div
              className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4"
              onClick={() => setEditorOpen(false)}
            >
              <div
                className="bg-white rounded-2xl max-w-2xl w-full max-h-[90vh] overflow-y-auto shadow-2xl border border-slate-200"
                onClick={(e) => e.stopPropagation()}
              >
                <div className="sticky top-0 bg-white px-6 py-4 border-b border-slate-100 flex items-center justify-between z-10">
                  <h3 className="text-lg font-extrabold text-slate-900">
                    {flowForm.id ? '프로세스 수정' : '새 프로세스 등록 (관리자)'}
                  </h3>
                  <button
                    type="button"
                    onClick={() => setEditorOpen(false)}
                    className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
                  >
                    <X className="w-5 h-5" />
                  </button>
                </div>

                <form onSubmit={handleSaveFlow} className="p-6 space-y-4">
                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
                      프로세스 제목 *
                    </label>
                    <input
                      type="text"
                      required
                      value={flowForm.title}
                      onChange={(e) => setFlowForm({ ...flowForm, title: e.target.value })}
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">카테고리</label>
                      <select
                        value={flowForm.category}
                        onChange={(e) => setFlowForm({ ...flowForm, category: e.target.value })}
                        className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        {ADMIN_CATEGORIES.map((cat) => (
                          <option key={cat} value={cat}>
                            {cat}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">난이도</label>
                      <select
                        value={flowForm.difficulty}
                        onChange={(e) => setFlowForm({ ...flowForm, difficulty: e.target.value })}
                        className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm bg-white"
                      >
                        <option value="입문">입문</option>
                        <option value="중급">중급</option>
                        <option value="고급">고급</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">작성자 표시명</label>
                      <input
                        type="text"
                        value={flowForm.author}
                        onChange={(e) => setFlowForm({ ...flowForm, author: e.target.value })}
                        className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">한 줄 요약</label>
                    <input
                      type="text"
                      value={flowForm.summary}
                      onChange={(e) => setFlowForm({ ...flowForm, summary: e.target.value })}
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
                      액션 태그 (쉼표로 구분)
                    </label>
                    <input
                      type="text"
                      value={flowForm.actionTagsText}
                      onChange={(e) => setFlowForm({ ...flowForm, actionTagsText: e.target.value })}
                      placeholder="예: 엑셀, Folder.GetFiles, LOOP"
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                    />
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">사전 준비물</label>
                      <input
                        type="text"
                        value={flowForm.prerequisites}
                        onChange={(e) => setFlowForm({ ...flowForm, prerequisites: e.target.value })}
                        className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">수정할 변수 안내</label>
                      <input
                        type="text"
                        value={flowForm.variablesGuide}
                        onChange={(e) => setFlowForm({ ...flowForm, variablesGuide: e.target.value })}
                        className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
                      작동 순서 가이드 (줄바꿈으로 단계 구분)
                    </label>
                    <textarea
                      rows={3}
                      value={flowForm.stepsGuideText}
                      onChange={(e) => setFlowForm({ ...flowForm, stepsGuideText: e.target.value })}
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm"
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 mb-1">
                      PAD Robin 스크립트 *
                    </label>
                    <textarea
                      required
                      rows={5}
                      value={flowForm.robinScript}
                      onChange={(e) => setFlowForm({ ...flowForm, robinScript: e.target.value })}
                      className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-xs font-mono"
                    />
                  </div>

                  <label className="flex items-center gap-2 cursor-pointer text-sm font-semibold text-slate-700">
                    <input
                      type="checkbox"
                      checked={flowForm.isPublished}
                      onChange={(e) => setFlowForm({ ...flowForm, isPublished: e.target.checked })}
                      className="w-4 h-4 rounded border-slate-300 text-blue-600"
                    />
                    사용자에게 즉시 공개 (`is_published = true`)
                  </label>

                  <div className="pt-2 flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setEditorOpen(false)}
                      className="px-4 py-2 rounded-xl border border-slate-300 text-sm font-semibold text-slate-600"
                    >
                      취소
                    </button>
                    <button
                      type="submit"
                      disabled={savingFlow}
                      className="px-5 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 disabled:opacity-60 text-white text-sm font-semibold inline-flex items-center gap-1.5"
                    >
                      {savingFlow && <Loader2 className="w-4 h-4 animate-spin" />}
                      {flowForm.id ? '변경 저장' : 'DB에 등록'}
                    </button>
                  </div>
                </form>
              </div>
            </div>
          )}
        </main>
      )}
    </ProtectedRoute>
  );
}

import React, { createContext, useCallback, useContext, useEffect, useMemo, useState } from 'react';
import {
  supabase,
  isSupabaseConfigured,
  getUserDisplayName
} from '../lib/supabase.js';

const AuthContext = createContext(null);

export function AuthProvider({ children }) {
  const [session, setSession] = useState(null);
  const [user, setUser] = useState(null);
  const [claims, setClaims] = useState(null);
  const [profile, setProfile] = useState(null);
  const [isLoading, setIsLoading] = useState(Boolean(supabase));
  const [isProfileLoading, setIsProfileLoading] = useState(false);
  const [isPasswordRecovery, setIsPasswordRecovery] = useState(false);

  const fetchProfile = useCallback(async (userId) => {
    if (!supabase || !userId) {
      setProfile(null);
      return null;
    }
    setIsProfileLoading(true);
    try {
      const { data, error } = await supabase
        .from('profiles')
        .select('id, email, nickname, role, created_at')
        .eq('id', userId)
        .maybeSingle();

      if (!error && data) {
        setProfile(data);
        return data;
      }
      setProfile(null);
      return null;
    } catch {
      setProfile(null);
      return null;
    } finally {
      setIsProfileLoading(false);
    }
  }, []);

  useEffect(() => {
    if (!supabase) {
      setIsLoading(false);
      return;
    }

    let isMounted = true;

    async function verifyInitialAuth() {
      try {
        const [claimsRes, sessionRes] = await Promise.all([
          typeof supabase.auth.getClaims === 'function'
            ? supabase.auth.getClaims().catch(() => ({ data: null, error: null }))
            : Promise.resolve({ data: null, error: null }),
          supabase.auth.getSession(),
        ]);

        if (!isMounted) return;

        const verifiedClaims = claimsRes?.data?.claims ?? null;
        const currentSession = sessionRes?.data?.session ?? null;

        if (verifiedClaims && currentSession?.user) {
          setClaims(verifiedClaims);
          setSession(currentSession);
          setUser(currentSession.user);
        } else if (currentSession?.access_token) {
          const { data: userData, error: userError } = await supabase.auth.getUser();
          if (!isMounted) return;
          if (!userError && userData?.user) {
            setSession(currentSession);
            setUser(userData.user);
            setClaims(verifiedClaims);
          } else {
            setSession(null);
            setUser(null);
            setClaims(null);
          }
        } else {
          setSession(null);
          setUser(null);
          setClaims(null);
        }
      } catch {
        if (!isMounted) return;
        setSession(null);
        setUser(null);
        setClaims(null);
      } finally {
        if (isMounted) setIsLoading(false);
      }
    }

    verifyInitialAuth();

    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((event, nextSession) => {
      if (!isMounted) return;
      if (event === 'PASSWORD_RECOVERY') {
        setIsPasswordRecovery(true);
      }
      if (event === 'SIGNED_OUT' || !nextSession) {
        setSession(null);
        setUser(null);
        setClaims(null);
        setProfile(null);
        setIsPasswordRecovery(false);
      } else {
        setSession(nextSession);
        setUser(nextSession.user ?? null);
      }
      setIsLoading(false);
    });

    return () => {
      isMounted = false;
      subscription.unsubscribe();
    };
  }, []);

  useEffect(() => {
    if (user?.id) {
      fetchProfile(user.id);
    } else {
      setProfile(null);
    }
  }, [user?.id, fetchProfile]);

  const signOut = useCallback(async () => {
    if (!supabase) return { error: null };
    const result = await supabase.auth.signOut();
    if (!result.error) {
      setSession(null);
      setUser(null);
      setClaims(null);
      setProfile(null);
    }
    return result;
  }, []);

  const refreshProfile = useCallback(async () => {
    if (!user?.id) return null;
    return fetchProfile(user.id);
  }, [user?.id, fetchProfile]);

  const clearPasswordRecovery = useCallback(() => {
    setIsPasswordRecovery(false);
  }, []);

  const role =
    profile?.role ||
    user?.app_metadata?.role ||
    claims?.app_metadata?.role ||
    'member';

  const value = useMemo(
    () => ({
      session,
      user,
      claims,
      profile,
      role,
      isAdmin: Boolean(user) && role === 'admin',
      isAuthenticated: Boolean(user),
      isLoading,
      isProfileLoading,
      isPasswordRecovery,
      isConfigured: isSupabaseConfigured,
      displayName: profile?.nickname?.trim() || getUserDisplayName(user),
      signOut,
      refreshProfile,
      clearPasswordRecovery,
    }),
    [session, user, claims, profile, role, isLoading, isProfileLoading, isPasswordRecovery, signOut, refreshProfile, clearPasswordRecovery]
  );

  return <AuthContext.Provider value={value}>{children}</AuthContext.Provider>;
}

export function useAuth() {
  const ctx = useContext(AuthContext);
  if (!ctx) {
    throw new Error('useAuth must be used within an AuthProvider');
  }
  return ctx;
}

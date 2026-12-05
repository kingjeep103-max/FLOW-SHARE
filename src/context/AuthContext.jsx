import React, { createContext, useContext, useEffect, useMemo, useState } from 'react';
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
  const [isLoading, setIsLoading] = useState(Boolean(supabase));

  useEffect(() => {
    if (!supabase) {
      setIsLoading(false);
      return;
    }

    let isMounted = true;

    async function verifyInitialAuth() {
      try {
        // Verify JWT signature/claims via getClaims() rather than blindly trusting local session storage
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
          // Fallback to server-verified getUser() when getClaims() returns no claims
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
      if (event === 'SIGNED_OUT' || !nextSession) {
        setSession(null);
        setUser(null);
        setClaims(null);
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

  const signOut = async () => {
    if (!supabase) return { error: null };
    const result = await supabase.auth.signOut();
    if (!result.error) {
      setSession(null);
      setUser(null);
      setClaims(null);
    }
    return result;
  };

  const value = useMemo(
    () => ({
      session,
      user,
      claims,
      isAuthenticated: Boolean(user),
      isLoading,
      isConfigured: isSupabaseConfigured,
      displayName: getUserDisplayName(user),
      signOut,
    }),
    [session, user, claims, isLoading]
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

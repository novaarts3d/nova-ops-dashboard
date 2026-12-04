import React, { createContext, useContext, useEffect, useRef, useState } from "react";
import { supabase } from "../supabaseClient.js";

const AuthContext = createContext(null);

export function useAuth() {
  const ctx = useContext(AuthContext);
  if (!ctx) throw new Error("useAuth must be used inside <AuthProvider>");
  return ctx;
}

export function AuthProvider({ children }) {
  const [session, setSession] = useState(undefined); // undefined = still checking
  const [permissions, setPermissions] = useState(null);
  const [permLoading, setPermLoading] = useState(false);
  const [permError, setPermError] = useState("");
  const permissionsRef = useRef(null);
  permissionsRef.current = permissions;

  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setSession(data.session));
    const { data: sub } = supabase.auth.onAuthStateChange((_event, s) => {
      // Supabase re-fires this event (SIGNED_IN / TOKEN_REFRESHED) every time the
      // browser tab regains focus. Keep the existing session object when it is the
      // same user so the app doesn't re-render / reload for nothing.
      setSession((prev) => {
        if (prev && s && prev.user?.id === s.user?.id) {
          return prev.access_token === s.access_token ? prev : s;
        }
        return s;
      });
    });
    return () => sub.subscription.unsubscribe();
  }, []);

  // Depend on the user's email only — not the whole session object — so a token
  // refresh doesn't re-fetch permissions or flash the loading screen.
  const email = session?.user?.email || null;

  useEffect(() => {
    if (!email) {
      setPermissions(null);
      return;
    }
    let cancelled = false;
    // Only show "loading" the first time (or after a different user logs in) —
    // never when permissions are already on screen.
    setPermissions((prev) => (prev && prev.email === email ? prev : null));
    setPermLoading(!permissionsRef.current || permissionsRef.current.email !== email);
    setPermError("");
    supabase
      .from("user_permissions")
      .select("*")
      .eq("email", email)
      .maybeSingle()
      .then(({ data, error }) => {
        if (cancelled) return;
        if (error) {
          setPermError(error.message);
        } else if (!data) {
          // Logged in via Supabase Auth but nobody's added them to
          // user_permissions yet — block access with a clear message rather
          // than silently showing (or hiding) the whole app.
          setPermError(
            "Your account isn't set up with any dashboard access yet. Ask your admin to add you in the Access Control tab."
          );
        } else {
          setPermissions(data);
        }
        setPermLoading(false);
      });
    return () => { cancelled = true; };
  }, [email]);

  const signOut = () => supabase.auth.signOut();

  return (
    <AuthContext.Provider value={{ session, permissions, permLoading, permError, signOut }}>
      {children}
    </AuthContext.Provider>
  );
}

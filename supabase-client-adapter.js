/* Chat-E browser adapter: keeps the existing runServer(functionName, ...args) UI contract. */
let chatESupabase = null;
let pendingChatETotpFactorId = '';

function initChatESupabase() {
  if (chatESupabase) return chatESupabase;
  const cfg = window.CHAT_E_SUPABASE_CONFIG || {};
  if (!window.supabase || !window.supabase.createClient) throw new Error('Supabase JS did not load. Check the internet connection or CDN script.');
  if (!cfg.url || cfg.url.includes('YOUR_PROJECT_REF') || !cfg.publishableKey || cfg.publishableKey.includes('YOUR_SUPABASE')) {
    throw new Error('Add your Supabase Project URL and publishable key to supabase-config.js first.');
  }
  try {
    window.localStorage.removeItem('chat-e-supabase-auth');
    window.localStorage.removeItem('echat_session_token');
  } catch (error) {
    console.warn('Could not clear a previously saved Chat-E session:', error);
  }
  chatESupabase = window.supabase.createClient(cfg.url, cfg.publishableKey, {
    auth: { persistSession: false, autoRefreshToken: true, detectSessionInUrl: false, storageKey: 'chat-e-supabase-auth' }
  });
  return chatESupabase;
}

async function chatEAccessToken() {
  const client = initChatESupabase();
  const { data, error } = await client.auth.getSession();
  if (error) throw error;
  return data.session?.access_token || sessionToken || '';
}

async function invokeChatEdge(functionName, args = [], allowAnonymous = false) {
  const cfg = window.CHAT_E_SUPABASE_CONFIG || {};
  const token = await chatEAccessToken();
  if (!allowAnonymous && !token) throw new Error('Please sign in to continue.');
  const headers = {
    'Content-Type': 'application/json',
    'apikey': cfg.publishableKey
  };
  if (token) headers.Authorization = `Bearer ${token}`;
  const response = await fetch(`${cfg.url}/functions/v1/chat-api`, {
    method: 'POST', headers, body: JSON.stringify({ functionName, args })
  });
  const payload = await response.json().catch(() => null);

if (!response.ok || payload?.status === 'error') {
  console.error('Chat-E HTTP status:', response.status);
  const nestedError = payload?.error;
  const rawDetails = payload?.message ?? payload?.msg ?? nestedError?.message ?? nestedError?.details ?? nestedError;
  let details = 'Unexpected server error.';
  if (typeof rawDetails === 'string') {
    details = rawDetails;
  } else if (rawDetails && typeof rawDetails === 'object') {
    try {
      details = JSON.stringify(rawDetails);
    } catch (_) {}
  } else if (payload) {
    try {
      details = JSON.stringify(payload);
    } catch (_) {}
  }

  throw new Error(
    `Chat-E backend failed (HTTP ${response.status}): ${details}`
  );
}

if (!payload) {
  throw new Error(`Supabase returned an invalid response (HTTP ${response.status}).`);
}

return payload;}

async function getChatEProfile() {
  return invokeChatEdge('getCurrentUser', []);
}

async function supabaseRegisterUser(data) {
  const client = initChatESupabase();
  const meta = {
    display_name: String(data.displayName || '').trim().slice(0, 60),
    bio: String(data.bio || 'Available').slice(0, 160),
    theme: String(data.theme || 'emerald'),
    avatar_url: String(data.avatarUrl || ''),
    mfa_method: String(data.mfaMethod || 'EMAIL').toUpperCase()
  };
  const { data: result, error } = await client.auth.signUp({
    email: String(data.email || '').trim().toLowerCase(),
    password: String(data.password || ''),
    options: { data: meta }
  });
  if (error) return { status: 'error', message: error.message };
  // Supabase may require email confirmation. In either case, ask the user to sign in
  // separately so their selected MFA method is always applied before app access.
  if (result.session) await client.auth.signOut();
  return {
    status: 'success', registrationPending: true,
    message: result.session
      ? 'Your Chat-E account has been created. Please sign in to verify your selected MFA method.'
      : 'Your account request has been created. Check your email to confirm the address, then sign in.'
  };
}

async function supabaseLoginUser(data) {
  const client = initChatESupabase();
  const { data: result, error } = await client.auth.signInWithPassword({
    email: String(data.email || '').trim().toLowerCase(), password: String(data.password || '')
  });
  if (error) return { status: 'error', message: error.message };
  if (!result.session) return { status: 'error', message: 'Supabase did not create a login session. Check your email confirmation settings.' };
  sessionToken = result.session.access_token;
  const state = await getChatEProfile();
  if (!state || state.status !== 'success' || !state.user) throw new Error(state?.message || 'Could not load your Chat-E profile.');
  const method = state.mfaMethod || 'EMAIL';
  if (method === 'AUTHENTICATOR') {
    const { data: factors, error: factorError } = await client.auth.mfa.listFactors();
    if (factorError) throw factorError;
    const factor = (factors?.totp || []).find(f => f.status === 'verified');
    if (!factor) return { status: 'success', user: { ...state.user, mfaSetupRequired: true }, sessionToken };
    const { data: challenge, error: challengeError } = await client.auth.mfa.challenge({ factorId: factor.id });
    if (challengeError) throw challengeError;
    return { status: 'success', requiresAuthenticator: true, challengeToken: `${factor.id}.${challenge.id}` };
  }
  const start = await invokeChatEdge('beginEmailMfa', []);
  if (start.status !== 'success') throw new Error(start.message || 'Could not send your sign-in code.');
  return { status: 'success', requiresOtp: true, email: result.user.email, message: start.message };
}

async function supabaseVerifyLoginAuthenticator(data) {
  const client = initChatESupabase();
  const parts = String(data.challengeToken || '').split('.');
  const factorId = parts[0], challengeId = parts[1];
  const code = String(data.code || '').trim();
  if (!factorId || !challengeId || !/^\d{6}$/.test(code)) return { status: 'error', message: 'Enter the six-digit Google Authenticator code.' };
  const { error } = await client.auth.mfa.verify({ factorId, challengeId, code });
  if (error) return { status: 'error', message: error.message };
  const { data: sessionData } = await client.auth.getSession();
  sessionToken = sessionData.session?.access_token || '';
  const state = await getChatEProfile();
  return { status: 'success', user: state.user, sessionToken };
}

async function supabaseBeginAuthenticatorSetup() {
  const client = initChatESupabase();
  const { data, error } = await client.auth.mfa.enroll({ factorType: 'totp', friendlyName: 'Chat-E Google Authenticator' });
  if (error) throw error;
  pendingChatETotpFactorId = data.id;
  return { status: 'success', factorId: data.id, secret: data.totp.secret, otpauthUrl: data.totp.uri };
}

async function supabaseConfirmAuthenticatorSetup(data) {
  const client = initChatESupabase();
  const code = String(data.code || '').trim();
  if (!/^\d{6}$/.test(code)) return { status: 'error', message: 'Enter the six-digit code from Google Authenticator.' };
  let factorId = pendingChatETotpFactorId;
  if (!factorId) {
    const { data: factors, error: factorError } = await client.auth.mfa.listFactors();
    if (factorError) throw factorError;
    factorId = (factors?.totp || []).find(f => f.status === 'unverified')?.id || '';
  }
  if (!factorId) return { status: 'error', message: 'No pending authenticator setup was found. Start setup again.' };
  const { data: challenge, error: challengeError } = await client.auth.mfa.challenge({ factorId });
  if (challengeError) throw challengeError;
  const { error } = await client.auth.mfa.verify({ factorId, challengeId: challenge.id, code });
  if (error) return { status: 'error', message: error.message };
  pendingChatETotpFactorId = '';
  const changed = await invokeChatEdge('setMfaMethod', [{ method: 'AUTHENTICATOR' }]);
  if (changed.status !== 'success') return changed;
  const { data: sessionData } = await client.auth.getSession();
  sessionToken = sessionData.session?.access_token || sessionToken;
  return { status: 'success', message: 'Google Authenticator is enabled for your account.' };
}

async function supabaseAuthenticatorStatus() {
  const client = initChatESupabase();
  const [profile, factorResult] = await Promise.all([getChatEProfile(), client.auth.mfa.listFactors()]);
  if (factorResult.error) throw factorResult.error;
  const enabled = (factorResult.data?.totp || []).some(f => f.status === 'verified');
  return { status: 'success', method: profile.mfaMethod || 'EMAIL', enabled };
}

async function supabaseSetMfaMethod(data) {
  const client = initChatESupabase();
  const method = String(data.method || '').toUpperCase();
  if (!['EMAIL', 'AUTHENTICATOR'].includes(method)) return { status: 'error', message: 'Choose Email or Google Authenticator.' };
  const { data: factorData, error: factorError } = await client.auth.mfa.listFactors();
  if (factorError) throw factorError;
  const allTotp = factorData?.totp || [];
  const verified = allTotp.find(f => f.status === 'verified');
  if (method === 'EMAIL' && !verified) {
    // Remove abandoned, unverified enrollment attempts so a cancelled setup can be restarted.
    for (const pending of allTotp.filter(f => f.status !== 'verified')) {
      try { await client.auth.mfa.unenroll({ factorId: pending.id }); } catch (_) {}
    }
    pendingChatETotpFactorId = '';
  }
  if (method === 'AUTHENTICATOR' && !verified) return { status: 'error', message: 'Set up and verify Google Authenticator before selecting it.' };
  // When switching an already-enrolled factor back on, verify possession before changing policy.
  if (method === 'AUTHENTICATOR' && verified && data.code) {
    const { data: challenge, error: challengeError } = await client.auth.mfa.challenge({ factorId: verified.id });
    if (challengeError) throw challengeError;
    const { error } = await client.auth.mfa.verify({ factorId: verified.id, challengeId: challenge.id, code: String(data.code) });
    if (error) return { status: 'error', message: error.message };
  }
  if (method === 'AUTHENTICATOR' && verified && !data.code) {
    const { data: sessionData } = await client.auth.getSession();
    const tokenPart = sessionData.session?.access_token ? sessionData.session.access_token.split('.')[1].replace(/-/g,'+').replace(/_/g,'/') : '';
    const claims = tokenPart ? JSON.parse(atob(tokenPart.padEnd(Math.ceil(tokenPart.length / 4) * 4, '='))) : {};
    if (claims.aal !== 'aal2') return { status: 'error', message: 'Enter your current Google Authenticator code to switch this method on.' };
  }
  if (method === 'EMAIL' && verified && data.code) {
    const { data: challenge, error: challengeError } = await client.auth.mfa.challenge({ factorId: verified.id });
    if (challengeError) throw challengeError;
    const { error } = await client.auth.mfa.verify({ factorId: verified.id, challengeId: challenge.id, code: String(data.code) });
    if (error) return { status: 'error', message: error.message };
  }
  return invokeChatEdge('setMfaMethod', [{ method }]);
}

async function supabaseDisableAuthenticator(data) {
  const client = initChatESupabase();
  const code = String(data.code || '').trim();
  const { data: factors, error: factorError } = await client.auth.mfa.listFactors();
  if (factorError) throw factorError;
  const factor = (factors?.totp || []).find(f => f.status === 'verified');
  if (!factor) return { status: 'error', message: 'No verified authenticator is attached to this account.' };
  const { data: challenge, error: challengeError } = await client.auth.mfa.challenge({ factorId: factor.id });
  if (challengeError) throw challengeError;
  const { error: verifyError } = await client.auth.mfa.verify({ factorId: factor.id, challengeId: challenge.id, code });
  if (verifyError) return { status: 'error', message: verifyError.message };
  const { error: unenrollError } = await client.auth.mfa.unenroll({ factorId: factor.id });
  if (unenrollError) throw unenrollError;
  const result = await invokeChatEdge('setMfaMethod', [{ method: 'EMAIL' }]);
  if (result.status === 'success') result.message = 'Google Authenticator disabled. Email verification is now selected.';
  return result;
}

async function chatERunServer(functionName, args) {
  const client = initChatESupabase();
  switch (functionName) {
    case 'registerUser': return supabaseRegisterUser(args[0] || {});
    case 'loginUser': return supabaseLoginUser(args[0] || {});
    case 'verifyLoginAuthenticator': return supabaseVerifyLoginAuthenticator(args[0] || {});
    case 'verifyLoginOtp': return invokeChatEdge('verifyLoginOtp', args);
    case 'forgotPassword': return invokeChatEdge('forgotPassword', args, true);
    case 'completePasswordReset': return invokeChatEdge('completePasswordReset', args, true);
    case 'logoutUser': {
      const { error } = await client.auth.signOut();
      sessionToken = '';
      if (error) return { status: 'error', message: error.message };
      return { status: 'success' };
    }
    case 'getAuthenticatorStatus': return supabaseAuthenticatorStatus();
    case 'beginAuthenticatorSetup': return supabaseBeginAuthenticatorSetup();
    case 'confirmAuthenticatorSetup': return supabaseConfirmAuthenticatorSetup(args[0] || {});
    case 'setMfaMethod': return supabaseSetMfaMethod(args[0] || {});
    case 'disableAuthenticator': return supabaseDisableAuthenticator(args[0] || {});
    default: return invokeChatEdge(functionName, args);
  }
}

async function chatERestoreSession() {
  const client = initChatESupabase();
  const { data, error } = await client.auth.getSession();
  if (error) throw error;
  const session = data.session;
  if (!session) return false;
  sessionToken = session.access_token;
  const state = await getChatEProfile();
  if (!state || state.status !== 'success' || !state.user) {
    await client.auth.signOut();
    sessionToken = '';
    return false;
  }
  if (state.mfaVerified) {
    await enterApp(state.user, session.access_token);
    return true;
  }
  // Do not silently resume an AAL1 session that has not completed its selected MFA step.
  await client.auth.signOut();
  sessionToken = '';
  showSuccess('Please sign in again and complete your selected MFA verification.');
  return false;
}

/* Explicit browser exports: required by the Chat-E HTML page. */
window.initChatESupabase = initChatESupabase;
window.chatERunServer = chatERunServer;
window.chatERestoreSession = chatERestoreSession;

import { createClient, SupabaseClient } from 'npm:@supabase/supabase-js@2';

const SUPABASE_URL = Deno.env.get('SUPABASE_URL') || Deno.env.get('CHAT_E_SUPABASE_URL') || '';
const ANON_KEY = Deno.env.get('SUPABASE_ANON_KEY') || Deno.env.get('CHAT_E_SUPABASE_ANON_KEY') || '';
const SERVICE_KEY = Deno.env.get('SUPABASE_SERVICE_ROLE_KEY') || Deno.env.get('CHAT_E_SUPABASE_SERVICE_ROLE_KEY') || '';
const MEDIA_BUCKET = 'chat-media';
const WALLPAPER_BUCKET = 'chat-wallpapers';
const corsHeaders = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type',
  'Access-Control-Allow-Methods': 'POST, OPTIONS',
};

type AnyRow = Record<string, any>;
const json = (body: AnyRow, status = 200) => new Response(JSON.stringify(body), {
  status, headers: { ...corsHeaders, 'Content-Type': 'application/json' },
});
const fail = (message: string, status = 400) => json({ status: 'error', message }, status);
const enc = new TextEncoder();

function decodeJwtPayload(token: string): AnyRow {
  try {
    const part = token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
    return JSON.parse(atob(part.padEnd(Math.ceil(part.length / 4) * 4, '=')));
  } catch { return {}; }
}
function toIsoOrNull(value: unknown): string | null {
  if (!value) return null;
  const d = new Date(String(value));
  return Number.isNaN(d.getTime()) ? null : d.toISOString();
}
function parseScheduledFor(value: unknown): { iso: string | null; error: string | null } {
  if (value === null || value === undefined || value === '') return { iso: null, error: null };
  const iso = toIsoOrNull(value);
  if (!iso || new Date(iso).getTime() <= Date.now()) {
    return { iso: null, error: 'Choose a valid future date and time.' };
  }
  return { iso, error: null };
}
function bool(value: unknown): boolean { return value === true || value === 'TRUE' || value === 'true' || value === 1; }
function safeJson(value: unknown, fallback: unknown = null): any {
  if (value === null || value === undefined || value === '') return fallback;
  if (typeof value !== 'string') return value;
  try { return JSON.parse(value); } catch { return fallback; }
}
function decodeBase64(input: string): Uint8Array {
  const clean = input.includes(',') ? input.slice(input.indexOf(',') + 1) : input;
  const binary = atob(clean);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}
async function sha256(value: string): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', enc.encode(value));
  return Array.from(new Uint8Array(digest)).map(x => x.toString(16).padStart(2, '0')).join('');
}
function randomCode(): string {
  const a = new Uint32Array(1);
  crypto.getRandomValues(a);
  return String(100000 + (a[0] % 900000));
}
function emailHtml(code: string, purpose: string): string {
  const action = purpose === 'RESET' ? 'reset your Chat-E password' : 'sign in to Chat-E';
  return `<div style="font-family:Arial,sans-serif;max-width:520px;margin:auto;color:#172033"><h2>Chat-E verification</h2><p>Use this code to ${action}:</p><div style="font-size:30px;letter-spacing:8px;font-weight:700;padding:16px;background:#f1f5f9;border-radius:12px;text-align:center">${code}</div><p>This code expires in 10 minutes. If you did not request it, you can ignore this email.</p></div>`;
}
async function sendCodeEmail(to: string, code: string, purpose: string) {
  const apiKey = Deno.env.get('RESEND_API_KEY');
  const from = Deno.env.get('EMAIL_MFA_FROM');
  if (!apiKey || !from) throw new Error('Email verification is not configured. Set RESEND_API_KEY and EMAIL_MFA_FROM in Supabase Edge Function secrets.');
  const response = await fetch('https://api.resend.com/emails', {
    method: 'POST',
    headers: { Authorization: `Bearer ${apiKey}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ from, to: [to], subject: purpose === 'RESET' ? 'Your Chat-E password reset code' : 'Your Chat-E sign-in code', html: emailHtml(code, purpose) }),
  });
  if (!response.ok) throw new Error(`Email provider rejected the message (${response.status}).`);
}

async function createEmailChallenge(admin: SupabaseClient, userId: string, sessionId: string | null, email: string, purpose: 'LOGIN' | 'RESET') {
  const { data: recent, error: recentError } = await admin.from('email_mfa_challenges').select('created_at')
    .eq('user_id', userId).eq('purpose', purpose).order('created_at', { ascending: false }).limit(1).maybeSingle();
  if (recentError) throw recentError;
  if (recent && Date.now() - new Date(recent.created_at).getTime() < 60_000) {
    throw new Error('Please wait one minute before requesting another verification code.');
  }
  const code = randomCode();
  const salt = crypto.randomUUID();
  const codeHash = await sha256(`${salt}:${code}`);
  const { error: removeError } = await admin.from('email_mfa_challenges').delete().eq('user_id', userId).eq('purpose', purpose);
  if (removeError) throw removeError;
  const { error } = await admin.from('email_mfa_challenges').insert({
    user_id: userId, session_id: sessionId, purpose, code_hash: codeHash, code_salt: salt,
    expires_at: new Date(Date.now() + 10 * 60 * 1000).toISOString(),
  });
  if (error) throw error;
  await sendCodeEmail(email, code, purpose);
}

async function getProfile(admin: SupabaseClient, userId: string) {
  const { data, error } = await admin.from('profiles').select('*').eq('id', userId).maybeSingle();
  if (error) throw error;
  if (!data) throw new Error('Chat-E profile was not found.');
  return data as AnyRow;
}
function publicUser(profile: AnyRow) {
  return {
    id: profile.id, email: profile.email, displayName: profile.display_name,
    theme: profile.theme || 'emerald', avatarUrl: profile.avatar_url || '', bio: profile.bio || 'Available',
    role: profile.role || 'USER', twoFactorEnabled: profile.mfa_method === 'AUTHENTICATOR',
  };
}
async function requireEmailMfa(admin: SupabaseClient, userId: string, sessionId: string) {
  const { data, error } = await admin.from('email_mfa_verifications').select('expires_at')
    .eq('user_id', userId).eq('session_id', sessionId).maybeSingle();
  if (error) throw error;
  return !!data && new Date(data.expires_at).getTime() > Date.now();
}
async function requireMfa(admin: SupabaseClient, profile: AnyRow, claims: AnyRow) {
  // A native Supabase TOTP step-up is sufficient even when the user is changing
  // the preferred method during the same authenticated session.
  if (claims.aal === 'aal2') return;
  if (profile.mfa_method === 'AUTHENTICATOR') throw new Error('MFA_REQUIRED_AUTHENTICATOR');
  const sessionId = String(claims.session_id || '');
  if (!sessionId || !(await requireEmailMfa(admin, profile.id, sessionId))) throw new Error('MFA_REQUIRED_EMAIL');
}
async function getUserIdByEmail(admin: SupabaseClient, email: string): Promise<string | null> {
  const { data, error } = await admin.from('profiles').select('id').eq('email', email.toLowerCase()).maybeSingle();
  if (error) throw error;
  return data?.id ?? null;
}
async function resolveMedia(admin: SupabaseClient, value: string, userId: string): Promise<string> {
  if (!value) return value;
  const signPath = async (path: string) => {
    const { data, error } = await admin.storage.from(MEDIA_BUCKET).createSignedUrl(path, 60 * 60 * 24 * 7);
    return error ? '' : (data?.signedUrl || '');
  };
  if (value.startsWith('storage://')) return (await signPath(value.slice('storage://'.length))) || '';
  if (value.startsWith('audio|storage://')) {
    const path = value.slice('audio|storage://'.length);
    return `audio|${(await signPath(path)) || ''}`;
  }
  if (value.startsWith('file|storage://')) {
    const parts = value.split('|');
    const path = (parts[1] || '').slice('storage://'.length);
    return `file|${(await signPath(path)) || ''}|${parts.slice(2).join('|')}`;
  }
  return value;
}
async function directMessageRows(admin: SupabaseClient, rows: AnyRow[]) {
  const ids = [...new Set(rows.flatMap(r => [r.sender_id, r.recipient_id]))];
  const { data: profiles } = ids.length ? await admin.from('profiles').select('id,email').in('id', ids) : { data: [] as AnyRow[] };
  const byId = new Map((profiles || []).map((p: AnyRow) => [p.id, p.email]));
  return Promise.all(rows.map(async r => ({
    messageId: r.id, senderId: r.sender_id, senderEmail: byId.get(r.sender_id) || '', recipientEmail: byId.get(r.recipient_id) || '',
    text: r.text, mediaUrl: await resolveMedia(admin, r.media_url || '', r.sender_id), pollData: r.poll_data ? JSON.stringify(r.poll_data) : '',
    scheduledFor: r.scheduled_for || '', timestamp: r.sent_at, isRead: r.is_read, isEdited: r.is_edited,
    isDeleted: r.is_deleted, reaction: r.reaction || '', expiresAt: r.expires_at || '', replyTo: r.reply_to || '',
    forwardedFrom: r.forwarded_from || '', isPinned: r.is_pinned,
  })));
}
async function groupMessageRows(admin: SupabaseClient, rows: AnyRow[]) {
  const ids = [...new Set(rows.map(r => r.sender_id))];
  const { data: profiles } = ids.length ? await admin.from('profiles').select('id,email').in('id', ids) : { data: [] as AnyRow[] };
  const byId = new Map((profiles || []).map((p: AnyRow) => [p.id, p.email]));
  return Promise.all(rows.map(async r => ({
    messageId: r.id, groupId: r.group_id, senderEmail: byId.get(r.sender_id) || '', text: r.text,
    mediaUrl: await resolveMedia(admin, r.media_url || '', r.sender_id), timestamp: r.sent_at, scheduledFor: r.scheduled_for || '',
    replyTo: r.reply_to || '', reaction: r.reaction || '', isDeleted: r.is_deleted,
    isEdited: r.is_edited, isPinned: r.is_pinned,
  })));
}
async function canAccessMessage(admin: SupabaseClient, userId: string, messageId: string) {
  const { data: direct } = await admin.from('messages').select('*').eq('id', messageId).maybeSingle();
  if (direct) {
    if (direct.sender_id !== userId && direct.recipient_id !== userId) throw new Error('Unauthorized.');
    return { type: 'direct', row: direct };
  }
  const { data: group } = await admin.from('group_messages').select('*').eq('id', messageId).maybeSingle();
  if (group) {
    const { data: membership } = await admin.from('group_members').select('id').eq('group_id', group.group_id).eq('member_id', userId).maybeSingle();
    if (!membership) throw new Error('Unauthorized.');
    return { type: 'group', row: group };
  }
  throw new Error('Message not found.');
}
async function signedWallpaper(admin: SupabaseClient, value: string, path: string | null) {
  if (path) {
    const { data, error } = await admin.storage.from(WALLPAPER_BUCKET).createSignedUrl(path, 60 * 60 * 24 * 7);
    if (!error && data?.signedUrl) return data.signedUrl;
  }
  return value || 'wp-default';
}

Deno.serve(async (req: Request) => {
  if (req.method === 'OPTIONS') return new Response('ok', { headers: corsHeaders });
  if (req.method !== 'POST') return fail('Method not allowed.', 405);
  try {
    if (!SUPABASE_URL || !ANON_KEY || !SERVICE_KEY) throw new Error('Supabase Edge Function secrets are incomplete.');
    const body = await req.json();
    const functionName = String(body.functionName || '');
    const args = Array.isArray(body.args) ? body.args : [];
    if (!functionName) return fail('Missing functionName.');
    const authHeader = req.headers.get('Authorization') || '';
    const token = authHeader.replace(/^Bearer\s+/i, '');
    const admin = createClient(SUPABASE_URL, SERVICE_KEY, { auth: { persistSession: false, autoRefreshToken: false } });
    const publicClient = createClient(SUPABASE_URL, ANON_KEY, { auth: { persistSession: false, autoRefreshToken: false } });

    // Public password-recovery endpoints intentionally run without a logged-in session.
    if (functionName === 'forgotPassword') {
      const payload = args[0] || {};
      const email = String(payload.email || '').trim().toLowerCase();
      if (!email) return fail('Enter your email address.');
      const userId = await getUserIdByEmail(admin, email);
      // Avoid revealing whether an address has a Chat-E account.
      if (userId) {
        await createEmailChallenge(admin, userId, null, email, 'RESET');
      }
      return json({ status: 'success', requiresOtp: true, message: 'If the account exists, a password reset code has been sent.' });
    }
    if (functionName === 'completePasswordReset') {
      const payload = args[0] || {};
      const email = String(payload.email || '').trim().toLowerCase();
      const code = String(payload.code || '').trim();
      const newPassword = String(payload.newPassword || '');
      if (newPassword.length < 8) return fail('Use at least 8 characters for your new password.');
      const userId = await getUserIdByEmail(admin, email);
      if (!userId) return fail('The code is incorrect or has expired.');
      const { data: challenge, error } = await admin.from('email_mfa_challenges').select('*').eq('user_id', userId).eq('purpose', 'RESET').is('used_at', null).order('created_at', { ascending: false }).limit(1).maybeSingle();
      if (error) throw error;
      if (!challenge || new Date(challenge.expires_at).getTime() < Date.now() || challenge.attempts >= 5) return fail('The code is incorrect or has expired.');
      const expected = await sha256(`${challenge.code_salt}:${code}`);
      if (expected !== challenge.code_hash) {
        await admin.from('email_mfa_challenges').update({ attempts: challenge.attempts + 1 }).eq('id', challenge.id);
        return fail('The code is incorrect or has expired.');
      }
      const { error: updateError } = await admin.auth.admin.updateUserById(userId, { password: newPassword });
      if (updateError) throw updateError;
      await admin.from('email_mfa_challenges').update({ used_at: new Date().toISOString() }).eq('id', challenge.id);
      return json({ status: 'success', message: 'Password updated. Please sign in again.' });
    }

    if (!token) return fail('Please sign in again.', 401);
    const userClient = createClient(SUPABASE_URL, ANON_KEY, {
      global: { headers: { Authorization: `Bearer ${token}` } },
      auth: { persistSession: false, autoRefreshToken: false },
    });
    const { data: authData, error: authError } = await userClient.auth.getUser(token);
    if (authError || !authData.user) return fail('Your Supabase session is invalid or expired. Please sign in again.', 401);
    const user = authData.user;
    const claims = decodeJwtPayload(token);
    const profile = await getProfile(admin, user.id);

    // Login-step exceptions: these are the only endpoints allowed before email MFA is completed.
    if (functionName === 'getCurrentUser') {
      const mfaVerified = profile.mfa_method === 'AUTHENTICATOR'
        ? claims.aal === 'aal2'
        : (!!claims.session_id && await requireEmailMfa(admin, user.id, String(claims.session_id)));
      return json({ status: 'success', user: publicUser(profile), mfaMethod: profile.mfa_method, mfaVerified });
    }
    if (functionName === 'beginEmailMfa') {
      if (profile.mfa_method !== 'EMAIL') return fail('Email verification is not your selected MFA method.');
      await createEmailChallenge(admin, user.id, String(claims.session_id || ''), user.email || profile.email, 'LOGIN');
      return json({ status: 'success', requiresOtp: true, message: 'A six-digit sign-in code was sent to your email.' });
    }
    if (functionName === 'verifyLoginOtp') {
      const payload = args[0] || {};
      const code = String(payload.code || '').trim();
      if (!/^\d{6}$/.test(code)) return fail('Enter the six-digit verification code.');
      if (profile.mfa_method !== 'EMAIL') return fail('Email verification is not your selected MFA method.');
      const sessionId = String(claims.session_id || '');
      const { data: challenge, error } = await admin.from('email_mfa_challenges').select('*')
        .eq('user_id', user.id).eq('session_id', sessionId).eq('purpose', 'LOGIN').is('used_at', null)
        .order('created_at', { ascending: false }).limit(1).maybeSingle();
      if (error) throw error;
      if (!challenge || new Date(challenge.expires_at).getTime() < Date.now() || challenge.attempts >= 5) return fail('The code is incorrect or has expired.');
      const expected = await sha256(`${challenge.code_salt}:${code}`);
      if (expected !== challenge.code_hash) {
        await admin.from('email_mfa_challenges').update({ attempts: challenge.attempts + 1 }).eq('id', challenge.id);
        return fail('The code is incorrect or has expired.');
      }
      const now = new Date().toISOString();
      await admin.from('email_mfa_challenges').update({ used_at: now, verified_at: now }).eq('id', challenge.id);
      await admin.from('email_mfa_verifications').upsert({ user_id: user.id, session_id: sessionId, verified_at: now, expires_at: new Date(Date.now() + 7 * 24 * 60 * 60 * 1000).toISOString() });
      return json({ status: 'success', sessionToken: token, user: publicUser(profile) });
    }
    if (functionName === 'getAuthenticatorStatus') {
      return json({ status: 'success', method: profile.mfa_method, enabled: profile.mfa_method === 'AUTHENTICATOR' });
    }
    if (functionName === 'setMfaMethod' && String((args[0] || {}).method || '').toUpperCase() === 'EMAIL' && profile.mfa_method === 'AUTHENTICATOR' && claims.aal !== 'aal2') {
      const { data: factors, error: factorError } = await userClient.auth.mfa.listFactors();
      if (factorError) throw factorError;
      const hasVerifiedFactor = (factors?.totp || []).some((f: AnyRow) => f.status === 'verified');
      if (!hasVerifiedFactor) {
        const { error: updateError } = await admin.from('profiles').update({ mfa_method: 'EMAIL', updated_at: new Date().toISOString() }).eq('id', user.id);
        if (updateError) throw updateError;
        return json({ status: 'success', method: 'EMAIL' });
      }
    }

    await requireMfa(admin, profile, claims);

    const payload = args[0] && typeof args[0] === 'object' ? args[0] : {};
    const email = String(user.email || profile.email).toLowerCase();
    const userId = user.id;

    switch (functionName) {
      case 'setMfaMethod': {
        const method = String(payload.method || '').toUpperCase();
        if (!['EMAIL', 'AUTHENTICATOR'].includes(method)) return fail('Choose Email or Google Authenticator.');
        if (method === 'AUTHENTICATOR' && claims.aal !== 'aal2') return fail('Verify Google Authenticator before selecting it.');
        const { error } = await admin.from('profiles').update({ mfa_method: method, updated_at: new Date().toISOString() }).eq('id', userId);
        if (error) throw error;
        return json({ status: 'success', method });
      }
      case 'setTheme': {
        const theme = String(payload.theme || 'emerald').slice(0, 20);
        const { error } = await admin.from('profiles').update({ theme, updated_at: new Date().toISOString() }).eq('id', userId);
        if (error) throw error;
        return json({ status: 'success', theme });
      }
      case 'getWallpaper': {
        const { data, error } = await admin.from('chat_preferences').select('wallpaper,wallpaper_path').eq('user_id', userId).maybeSingle();
        if (error) throw error;
        const value = await signedWallpaper(admin, data?.wallpaper || 'wp-default', data?.wallpaper_path || null);
        return json({ status: 'success', wallpaper: value });
      }
      case 'setWallpaper': {
        let wallpaper = String(payload.wallpaper || 'wp-default');
        let wallpaperPath: string | null = null;
        if (wallpaper.startsWith('data:image/')) {
          const match = wallpaper.match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/i);
          if (!match) return fail('Wallpaper must be a JPEG, PNG or WEBP image.');
          const bytes = decodeBase64(match[2]);
          if (bytes.length > 1_800_000) return fail('Wallpaper is too large. Choose a smaller image.');
          const ext = match[1].split('/')[1].replace('jpeg', 'jpg');
          wallpaperPath = `${userId}/wallpapers/${crypto.randomUUID()}.${ext}`;
          const { error: uploadError } = await admin.storage.from(WALLPAPER_BUCKET).upload(wallpaperPath, bytes, { contentType: match[1], upsert: false });
          if (uploadError) throw uploadError;
          wallpaper = 'custom';
        } else if (!['wp-default','wp-midnight','wp-emerald-glow','wp-aurora','wp-dots'].includes(wallpaper)) {
          return fail('Unsupported wallpaper option.');
        }
        const { error } = await admin.from('chat_preferences').upsert({ user_id: userId, wallpaper, wallpaper_path: wallpaperPath, updated_at: new Date().toISOString() });
        if (error) throw error;
        const result = await signedWallpaper(admin, wallpaper, wallpaperPath);
        return json({ status: 'success', wallpaper: result });
      }
      case 'updateProfile': {
        const update: AnyRow = { updated_at: new Date().toISOString() };
        if (payload.displayName !== undefined) {
          const displayName = String(payload.displayName || '').trim().slice(0, 60);
          if (!displayName) return fail('Display name cannot be empty.');
          update.display_name = displayName;
        }
        if (payload.bio !== undefined) update.bio = String(payload.bio ?? '').slice(0, 160);
        if (Object.prototype.hasOwnProperty.call(payload, 'avatarUrl')) {
          const avatar = String(payload.avatarUrl ?? '');
          if (avatar.length > 48000) return fail('Profile picture is too large. Choose a smaller image.');
          update.avatar_url = avatar;
        }
        const { data, error } = await admin.from('profiles').update(update).eq('id', userId).select('*').single();
        if (error) throw error;
        return json({ status: 'success', user: { displayName: data.display_name, avatarUrl: data.avatar_url, bio: data.bio } });
      }
      case 'getRegisteredUsers': {
        const { data: people, error } = await admin.from('profiles').select('id,email,display_name,avatar_url,bio,last_active').neq('id', userId).order('display_name');
        if (error) throw error;
        const { data: contacts, error: contactsError } = await admin.from('contacts').select('*').eq('owner_id', userId);
        if (contactsError) throw contactsError;
        const { data: unread, error: unreadError } = await admin.from('messages').select('sender_id,scheduled_for').eq('recipient_id', userId).eq('is_read', false).eq('is_deleted', false).eq('scheduled_cancelled', false);
        if (unreadError) throw unreadError;
        const contactMap = new Map((contacts || []).map((c: AnyRow) => [c.contact_id, c]));
        const counts = new Map<string, number>();
        (unread || []).forEach((m: AnyRow) => {
          if (!m.scheduled_for || new Date(m.scheduled_for).getTime() <= Date.now()) {
            counts.set(m.sender_id, (counts.get(m.sender_id) || 0) + 1);
          }
        });
        const result = (people || []).filter((p: AnyRow) => !contactMap.get(p.id)?.is_deleted).map((p: AnyRow) => {
          const c = contactMap.get(p.id) || {};
          return { email: p.email, displayName: p.display_name, avatarUrl: p.avatar_url || '', bio: p.bio || 'Available', nickname: c.nickname || '', effectiveName: c.nickname || p.display_name, isPinned: !!c.is_pinned, isBlocked: !!c.is_blocked, isArchived: !!c.is_archived, isMuted: !!c.is_muted, folder: c.folder || 'General', unreadCount: counts.get(p.id) || 0, lastActive: p.last_active, isOnline: !!p.last_active && Date.now() - new Date(p.last_active).getTime() < 120000 };
        });
        return json({ status: 'success', users: result });
      }
      case 'addUser': {
        const targetEmail = String(payload.targetEmail || '').trim().toLowerCase();
        if (!targetEmail || targetEmail === email) return fail('Enter another registered Chat-E email address.');
        const targetId = await getUserIdByEmail(admin, targetEmail);
        if (!targetId) return fail('That email does not have a Chat-E account yet.');
        const { error } = await admin.from('contacts').upsert({ owner_id: userId, contact_id: targetId, nickname: String(payload.targetName || '').slice(0,60), is_deleted: false, updated_at: new Date().toISOString() }, { onConflict: 'owner_id,contact_id' });
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'deleteContact': {
        const contactEmail = String(payload.contactEmail || '').trim().toLowerCase();
        const targetId = await getUserIdByEmail(admin, contactEmail);
        if (!targetId || targetId === userId) return fail('Contact not found.');
        const { error } = await admin.from('contacts').upsert({
          owner_id: userId, contact_id: targetId, is_deleted: true, updated_at: new Date().toISOString(),
        }, { onConflict: 'owner_id,contact_id' });
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'setNickname':
      case 'setContactNickname':
      case 'togglePin':
      case 'toggleBlock':
      case 'toggleArchive':
      case 'toggleMute': {
        const contactEmail = String(payload.contactEmail || '').toLowerCase();
        const targetId = await getUserIdByEmail(admin, contactEmail);
        if (!targetId) return fail('Contact not found.');
        const patch: AnyRow = { updated_at: new Date().toISOString() };
        if (functionName === 'setNickname' || functionName === 'setContactNickname') patch.nickname = String(payload.nickname || '').slice(0,60);
        if (functionName === 'togglePin') patch.is_pinned = bool(payload.isPinned);
        if (functionName === 'toggleBlock') patch.is_blocked = bool(payload.isBlocked);
        if (functionName === 'toggleArchive') patch.is_archived = bool(payload.isArchived);
        if (functionName === 'toggleMute') patch.is_muted = bool(payload.isMuted);
        const { error } = await admin.from('contacts').upsert({ owner_id: userId, contact_id: targetId, ...patch }, { onConflict: 'owner_id,contact_id' });
        if (error) throw error;
        return json({ status: 'success', ...(patch.nickname !== undefined ? { nickname: patch.nickname } : {}), ...(patch.is_pinned !== undefined ? { isPinned: patch.is_pinned } : {}), ...(patch.is_blocked !== undefined ? { isBlocked: patch.is_blocked } : {}), ...(patch.is_archived !== undefined ? { isArchived: patch.is_archived } : {}), ...(patch.is_muted !== undefined ? { isMuted: patch.is_muted } : {}) });
      }
      case 'sendMessage': {
        const recipientEmail = String(payload.recipientEmail || '').toLowerCase();
        const recipientId = await getUserIdByEmail(admin, recipientEmail);
        if (!recipientId || recipientId === userId) return fail('Recipient must be another registered user.');
        const { data: block } = await admin.from('contacts').select('id').eq('owner_id', recipientId).eq('contact_id', userId).eq('is_blocked', true).maybeSingle();
        if (block) return fail('This user has blocked you.');
        const schedule = parseScheduledFor(payload.scheduledFor);
        if (schedule.error) return fail(schedule.error);
        const { data, error } = await admin.from('messages').insert({
          sender_id: userId, recipient_id: recipientId, text: String(payload.text || '').slice(0,5000),
          media_url: String(payload.mediaUrl || ''), poll_data: safeJson(payload.pollData, null),
          scheduled_for: schedule.iso, expires_at: toIsoOrNull(payload.expiresAt),
          ...(schedule.iso ? { sent_at: schedule.iso } : {}),
          reply_to: payload.replyTo || null, forwarded_from: String(payload.forwardedFrom || ''),
        }).select('id,sent_at').single();
        if (error) throw error;
        return json({ status: 'success', messageId: data.id, lastSync: new Date(data.sent_at).getTime().toString() });
      }
      case 'getConversation': {
        const partnerEmail = String(args[1] || '').toLowerCase();
        const partnerId = await getUserIdByEmail(admin, partnerEmail);
        if (!partnerId) return fail('Conversation partner was not found.');
        const clientSync = String(args[2] || '');
        const limit = Math.min(Math.max(Number(args[3]) || 40, 10), 100);
        const before = toIsoOrNull(args[4]);
        const pairFilter = `and(sender_id.eq.${userId},recipient_id.eq.${partnerId}),and(sender_id.eq.${partnerId},recipient_id.eq.${userId})`;
        let outgoingQuery = admin.from('messages').select('*').eq('sender_id', userId).eq('recipient_id', partnerId).eq('scheduled_cancelled', false).order('sent_at', { ascending: false }).limit(limit + 1);
        let incomingQuery = admin.from('messages').select('*').eq('sender_id', partnerId).eq('recipient_id', userId).eq('scheduled_cancelled', false).or(`scheduled_for.is.null,scheduled_for.lte.${new Date().toISOString()}`).order('sent_at', { ascending: false }).limit(limit + 1);
        if (before) {
          outgoingQuery = outgoingQuery.lt('sent_at', before);
          incomingQuery = incomingQuery.lt('sent_at', before);
        }
        const [outgoingResult, incomingResult] = await Promise.all([outgoingQuery, incomingQuery]);
        if (outgoingResult.error) throw outgoingResult.error;
        if (incomingResult.error) throw incomingResult.error;
        const fetchedRows = [...(outgoingResult.data || []), ...(incomingResult.data || [])]
          .sort((a: AnyRow, b: AnyRow) => new Date(b.sent_at).getTime() - new Date(a.sent_at).getTime());
        const now = Date.now();
        const rows = fetchedRows.filter((r: AnyRow) => !r.expires_at || new Date(r.expires_at).getTime() > now);
        const messages = rows.slice(0, limit);
        const hasMore = rows.length > limit;
        const { data: syncRow, error: syncError } = await admin.from('messages').select('updated_at').or(pairFilter).order('updated_at', { ascending: false }).limit(1).maybeSingle();
        if (syncError) throw syncError;
        const visibleScheduledIds = fetchedRows.filter((r: AnyRow) => r.scheduled_for && new Date(r.scheduled_for).getTime() <= now && !r.is_deleted).map((r: AnyRow) => r.id).sort().join(',');
        const lastSync = `${new Date(syncRow?.updated_at || messages[0]?.sent_at || new Date().toISOString()).getTime()}:${visibleScheduledIds}`;
        if (!before && clientSync && clientSync === lastSync) return json({ status: 'unchanged', lastSync });
        const mapped = await directMessageRows(admin, messages.reverse());
        const pinnedMessage = mapped.slice().reverse().find((m: AnyRow) => m.isPinned && !m.isDeleted) || null;
        return json({ status: 'success', messages: mapped, hasMore, pinnedMessage, lastSync });
      }
      case 'markMessagesAsRead':
      case 'markRead': {
        const otherEmail = String(payload.otherUserEmail || '').toLowerCase();
        const otherId = await getUserIdByEmail(admin, otherEmail);
        if (!otherId) return fail('Contact not found.');
        const { error } = await admin.from('messages').update({ is_read: true, updated_at: new Date().toISOString() }).eq('sender_id', otherId).eq('recipient_id', userId).eq('is_read', false).eq('scheduled_cancelled', false).or(`scheduled_for.is.null,scheduled_for.lte.${new Date().toISOString()}`);
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'editMessage': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        if (found.row.sender_id !== userId) return fail('You can only edit your own messages.');
        const text = String(payload.newText || '').trim().slice(0,5000);
        if (!text) return fail('Message text cannot be empty.');
        const table = found.type === 'direct' ? 'messages' : 'group_messages';
        const { error } = await admin.from(table).update({ text, is_edited: true }).eq('id', messageId);
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'deleteMessage': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        if (found.row.sender_id !== userId) return fail('You can only delete your own messages.');
        const table = found.type === 'direct' ? 'messages' : 'group_messages';
        const patch = found.type === 'direct'
          ? { is_deleted: true, text: 'This message was deleted', media_url: '', poll_data: null, is_pinned: false }
          : { is_deleted: true, text: 'This message was deleted', media_url: '', is_pinned: false };
        const { error } = await admin.from(table).update(patch).eq('id', messageId);
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'cancelScheduledMessage': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        if (found.row.sender_id !== userId) return fail('You can only cancel your own scheduled messages.');
        if (!found.row.scheduled_for || new Date(found.row.scheduled_for).getTime() <= Date.now()) {
          return fail('This message is no longer scheduled and cannot be cancelled.');
        }
        const table = found.type === 'direct' ? 'messages' : 'group_messages';
        const { data: cancelled, error } = await admin.from(table).update({
          scheduled_cancelled: true, is_deleted: true, scheduled_for: null, updated_at: new Date().toISOString(),
        }).eq('id', messageId).eq('sender_id', userId).eq('scheduled_cancelled', false).gt('scheduled_for', new Date().toISOString())
          .select('id').maybeSingle();
        if (error) throw error;
        if (!cancelled) return fail('This message is no longer scheduled and cannot be cancelled.');
        return json({ status: 'success' });
      }
      case 'reactMessage': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        const table = found.type === 'direct' ? 'messages' : 'group_messages';
        const { error } = await admin.from(table).update({ reaction: String(payload.reaction || '').slice(0,16) }).eq('id', messageId);
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'togglePinMessage': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        const table = found.type === 'direct' ? 'messages' : 'group_messages';
        const next = !found.row.is_pinned;
        const { error } = await admin.from(table).update({ is_pinned: next }).eq('id', messageId);
        if (error) throw error;
        return json({ status: 'success', isPinned: next });
      }
      case 'toggleStarMessage': {
        const messageId = String(payload.messageId || '');
        await canAccessMessage(admin, userId, messageId);
        const { data: existing } = await admin.from('starred_messages').select('id').eq('user_id', userId).eq('message_id', messageId).maybeSingle();
        if (existing) {
          const { error } = await admin.from('starred_messages').delete().eq('id', existing.id); if (error) throw error;
          return json({ status: 'success', starred: false });
        }
        const { error } = await admin.from('starred_messages').insert({ user_id: userId, message_id: messageId, chat_target: String(payload.chatTarget || ''), is_group: bool(payload.isGroup), text_snippet: String(payload.textSnippet || '').slice(0,200) });
        if (error) throw error;
        return json({ status: 'success', starred: true });
      }
      case 'getStarredMessages': {
        const { data, error } = await admin.from('starred_messages').select('*').eq('user_id', userId).order('created_at', { ascending: false }).limit(200);
        if (error) throw error;
        return json({ status: 'success', items: (data || []).map((r: AnyRow) => ({ messageId: r.message_id, chatTarget: r.chat_target, isGroup: r.is_group, textSnippet: r.text_snippet, timestamp: r.created_at })) });
      }
      case 'setTyping':
      case 'setTypingStatus': {
        const partnerId = await getUserIdByEmail(admin, String(payload.partnerEmail || '').toLowerCase());
        if (!partnerId) return fail('Contact not found.');
        const { error } = await admin.from('typing_status').upsert({ user_id: userId, partner_id: partnerId, is_typing: bool(payload.isTyping), updated_at: new Date().toISOString() });
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'getTyping':
      case 'getTypingStatus': {
        const partnerId = await getUserIdByEmail(admin, String(args[1] || payload.partnerEmail || '').toLowerCase());
        if (!partnerId) return json({ status: 'success', isTyping: false });
        const { data, error } = await admin.from('typing_status').select('is_typing,updated_at').eq('user_id', partnerId).eq('partner_id', userId).maybeSingle();
        if (error) throw error;
        return json({ status: 'success', isTyping: !!data?.is_typing && Date.now() - new Date(data.updated_at).getTime() < 15000 });
      }
      case 'heartbeat': {
        const { error } = await admin.from('profiles').update({ last_active: new Date().toISOString() }).eq('id', userId);
        if (error) throw error;
        return json({ status: 'success' });
      }
      case 'createGroup': {
        const name = String(payload.name || '').trim().slice(0,60);
        if (!name) return fail('Group name is required.');
        const memberEmails = Array.isArray(payload.members) ? payload.members.slice(0,49) : [];
        const memberIds = [...new Set([userId, ...(await Promise.all(memberEmails.map((e: string) => getUserIdByEmail(admin, String(e).toLowerCase())))).filter(Boolean)])];
        const { data: group, error } = await admin.from('chat_groups').insert({ name, description: String(payload.description || '').slice(0,200), created_by: userId }).select('id,name').single();
        if (error) throw error;
        const memberRows = memberIds.map(id => ({ group_id: group.id, member_id: id, role: id === userId ? 'ADMIN' : 'MEMBER' }));
        const { error: memberError } = await admin.from('group_members').insert(memberRows);
        if (memberError) throw memberError;
        return json({ status: 'success', groupId: group.id, name: group.name });
      }
      case 'getGroupsForUser': {
        const { data: memberships, error } = await admin.from('group_members').select('group_id,role').eq('member_id', userId);
        if (error) throw error;
        const groupIds = (memberships || []).map((m: AnyRow) => m.group_id);
        if (!groupIds.length) return json({ status: 'success', groups: [] });
        const { data: groups, error: groupError } = await admin.from('chat_groups').select('id,name,description').in('id', groupIds);
        if (groupError) throw groupError;
        const roleById = new Map((memberships || []).map((m: AnyRow) => [m.group_id, m.role]));
        return json({ status: 'success', groups: (groups || []).map((g: AnyRow) => ({ groupId: g.id, name: g.name, description: g.description, role: roleById.get(g.id) })) });
      }
      case 'getGroupMembers': {
        const groupId = String(args[1] || payload.groupId || '');
        const { data: own } = await admin.from('group_members').select('id').eq('group_id', groupId).eq('member_id', userId).maybeSingle();
        if (!own) return fail('Not a member of this group.');
        const { data: members, error } = await admin.from('group_members').select('member_id,role').eq('group_id', groupId);
        if (error) throw error;
        const ids = (members || []).map((m: AnyRow) => m.member_id);
        const { data: people } = await admin.from('profiles').select('id,email,display_name,avatar_url').in('id', ids);
        const map = new Map((people || []).map((p: AnyRow) => [p.id,p]));
        return json({ status: 'success', members: (members || []).map((m: AnyRow) => ({ email: map.get(m.member_id)?.email || '', displayName: map.get(m.member_id)?.display_name || '', avatarUrl: map.get(m.member_id)?.avatar_url || '', role: m.role })) });
      }
      case 'addGroupMember':
      case 'removeGroupMember': {
        const groupId = String(payload.groupId || '').trim();
        const targetEmail = String(payload.memberEmail || '').trim().toLowerCase();
        const targetId = await getUserIdByEmail(admin, targetEmail);
        if (!targetId) return fail('User does not have a Chat-E account.');
        const { data: own } = await admin.from('group_members').select('role').eq('group_id', groupId).eq('member_id', userId).maybeSingle();
        if (!own) return fail('You are not a member of this group.');
        if (functionName === 'addGroupMember') {
          if (own.role !== 'ADMIN') return fail('Only group admins can add members.');
          const { count } = await admin.from('group_members').select('*', { count: 'exact', head: true }).eq('group_id', groupId);
          if ((count || 0) >= 50) return fail('Group is at the 50-member limit.');
          const { error } = await admin.from('group_members').insert({ group_id: groupId, member_id: targetId, role: 'MEMBER' });
          if (error) throw error;
        } else {
          if (own.role !== 'ADMIN' && targetId !== userId) return fail('Only group admins can remove other members.');
          const { error } = await admin.from('group_members').delete().eq('group_id', groupId).eq('member_id', targetId);
          if (error) throw error;
        }
        return json({ status: 'success' });
      }
      case 'sendGroupMessage': {
        const groupId = String(payload.groupId || '');
        const { data: member } = await admin.from('group_members').select('id').eq('group_id', groupId).eq('member_id', userId).maybeSingle();
        if (!member) return fail('You are not a member of this group.');
        const text = String(payload.text || '').slice(0,5000);
        const mediaUrl = String(payload.mediaUrl || '');
        if (!text && !mediaUrl) return fail('Message content is required.');
        const schedule = parseScheduledFor(payload.scheduledFor);
        if (schedule.error) return fail(schedule.error);
        const { data, error } = await admin.from('group_messages').insert({
          group_id: groupId, sender_id: userId, text, media_url: mediaUrl, reply_to: payload.replyTo || null,
          scheduled_for: schedule.iso, ...(schedule.iso ? { sent_at: schedule.iso } : {}),
        }).select('id,sent_at').single();
        if (error) throw error;
        return json({ status: 'success', messageId: data.id, lastSync: String(new Date(data.sent_at).getTime()) });
      }
      case 'getGroupConversation': {
        const groupId = String(args[1] || payload.groupId || '');
        const { data: member } = await admin.from('group_members').select('id').eq('group_id', groupId).eq('member_id', userId).maybeSingle();
        if (!member) return fail('You are not a member of this group.');
        const clientSync = String(args[2] || '');
        const limit = Math.min(Math.max(Number(args[3]) || 40, 10), 100);
        const before = toIsoOrNull(args[4]);
        const now = Date.now();
        let q = admin.from('group_messages').select('*').eq('group_id', groupId).eq('scheduled_cancelled', false)
          .or(`sender_id.eq.${userId},scheduled_for.is.null,scheduled_for.lte.${new Date(now).toISOString()}`)
          .order('sent_at', { ascending: false }).limit(limit + 1);
        if (before) q = q.lt('sent_at', before);
        const { data: rows, error } = await q;
        if (error) throw error;
        const selected = (rows || []).slice(0,limit);
        const hasMore = (rows || []).length > limit;
        const { data: syncRow, error: syncError } = await admin.from('group_messages').select('updated_at').eq('group_id', groupId).order('updated_at', { ascending: false }).limit(1).maybeSingle();
        if (syncError) throw syncError;
        const visibleScheduledIds = (rows || []).filter((r: AnyRow) => r.scheduled_for && new Date(r.scheduled_for).getTime() <= now && !r.is_deleted).map((r: AnyRow) => r.id).sort().join(',');
        const lastSync = `${new Date(syncRow?.updated_at || selected[0]?.sent_at || new Date().toISOString()).getTime()}:${visibleScheduledIds}`;
        if (!before && clientSync && clientSync === lastSync) return json({ status: 'unchanged', lastSync });
        const mapped = await groupMessageRows(admin, selected.reverse());
        const pinnedMessage = mapped.slice().reverse().find((m: AnyRow) => m.isPinned && !m.isDeleted) || null;
        return json({ status: 'success', messages: mapped, hasMore, pinnedMessage, lastSync });
      }
      case 'votePoll': {
        const messageId = String(payload.messageId || '');
        const found = await canAccessMessage(admin, userId, messageId);
        if (found.type !== 'direct') return fail('Poll voting is currently supported in direct chats only.');
        const poll = safeJson(found.row.poll_data, null);
        if (!poll || !Array.isArray(poll.options)) return fail('Invalid poll structure.');
        const optionIndex = Number(payload.optionIndex);
        if (!Number.isInteger(optionIndex) || optionIndex < 0 || optionIndex >= poll.options.length) return fail('Choose a valid poll option.');
        poll.votes = poll.votes || {};
        poll.votes[email] = optionIndex;
        const { error } = await admin.from('messages').update({ poll_data: poll }).eq('id', messageId);
        if (error) throw error;
        return json({ status: 'success', poll });
      }
      case 'reportUser': {
        const targetId = await getUserIdByEmail(admin, String(payload.reportedEmail || '').toLowerCase());
        const reason = String(payload.reason || '').trim().slice(0,80);
        if (!targetId || targetId === userId || !reason) return fail('Choose a valid user and a reason for the report.');
        const { error } = await admin.from('reports').insert({ reporter_id: userId, reported_id: targetId, reason, details: String(payload.details || '').slice(0,1000) });
        if (error) throw error;
        return json({ status: 'success', message: 'Report submitted for review.' });
      }
      case 'getCallHistory': {
        const { data, error } = await admin.from('call_history').select('*').or(`caller_id.eq.${userId},recipient_id.eq.${userId}`).order('started_at', { ascending: false }).limit(50);
        if (error) throw error;
        const ids = [...new Set((data || []).flatMap((r: AnyRow) => [r.caller_id,r.recipient_id]))];
        const { data: ppl } = ids.length ? await admin.from('profiles').select('id,email').in('id',ids) : { data: [] as AnyRow[] };
        const map = new Map((ppl || []).map((p: AnyRow) => [p.id,p.email]));
        return json({ status: 'success', calls: (data || []).map((r: AnyRow) => ({ callId:r.call_id, callerEmail:map.get(r.caller_id)||'', recipientEmail:map.get(r.recipient_id)||'', callType:r.call_type, startedAt:r.started_at, endedAt:r.ended_at, status:r.status })) });
      }
      case 'signalCall': {
        const action = String(payload.callAction || '');
        const callId = String(payload.callId || '');
        const recipientEmail = String(payload.recipientEmail || '').toLowerCase();
        if (action === 'offer') {
          const recipientId = await getUserIdByEmail(admin, recipientEmail);
          if (!recipientId || recipientId === userId || !payload.signal) return fail('A valid recipient and WebRTC offer are required.');
          const { data: blocked } = await admin.from('contacts').select('id').eq('owner_id', recipientId).eq('contact_id', userId).eq('is_blocked', true).maybeSingle();
          if (blocked) return fail('This user has blocked you.');
          const { data: active } = await admin.from('calls').select('id').or(`and(caller_id.eq.${userId},recipient_id.eq.${recipientId}),and(caller_id.eq.${recipientId},recipient_id.eq.${userId})`).in('status',['RINGING','CONNECTED']).order('started_at',{ascending:false}).limit(1);
          if (active?.length && Date.now() - new Date(active[0].started_at).getTime() < 120000) return fail('One of these users is already in a call.');
          const started = new Date().toISOString();
          const { data, error } = await admin.from('calls').insert({ caller_id:userId, recipient_id:recipientId, call_type:payload.callType === 'video' ? 'video':'audio', offer_signal:payload.signal, status:'RINGING', started_at:started }).select('id').single();
          if (error) throw error;
          await admin.from('call_history').insert({ call_id:data.id, caller_id:userId, recipient_id:recipientId, call_type:payload.callType === 'video' ? 'video':'audio', started_at:started, status:'RINGING' });
          return json({ status:'success', callId:data.id });
        }
        const { data: call, error } = await admin.from('calls').select('*').eq('id',callId).maybeSingle();
        if (error) throw error;
        if (!call) return fail('Call not found.');
        if (call.caller_id !== userId && call.recipient_id !== userId) return fail('You are not a participant in this call.');
        if (action === 'answer') {
          if (call.recipient_id !== userId || call.status !== 'RINGING' || !payload.signal) return fail('Only the invited recipient can answer a ringing call.');
          const { error: updateError } = await admin.from('calls').update({ answer_signal:payload.signal, status:'CONNECTED' }).eq('id',callId);
          if (updateError) throw updateError;
          await admin.from('call_history').update({ status:'CONNECTED' }).eq('call_id',callId);
          return json({ status:'success', callId });
        }
        if (action === 'candidate') {
          if (!payload.candidate || !['RINGING','CONNECTED'].includes(call.status)) return fail('Call is no longer active.');
          const field = call.caller_id === userId ? 'caller_candidates':'recipient_candidates';
          const items = Array.isArray(call[field]) ? call[field] : [];
          if (items.length >= 100) return fail('ICE candidate limit reached for this call.');
          items.push(payload.candidate);
          const { error: updateError } = await admin.from('calls').update({ [field]:items }).eq('id',callId);
          if (updateError) throw updateError;
          return json({ status:'success', callId });
        }
        if (action === 'end') {
          const finalStatus = call.status === 'CONNECTED' ? 'ENDED' : (call.recipient_id === userId ? 'DECLINED':'MISSED');
          const now = new Date().toISOString();
          await admin.from('calls').update({ status:'ENDED', ended_at:now }).eq('id',callId);
          await admin.from('call_history').update({ status:finalStatus, ended_at:now }).eq('call_id',callId);
          return json({ status:'success', callId, callStatus:finalStatus });
        }
        return fail('Invalid call action.');
      }
      case 'checkCalls':
      case 'checkIncomingCalls': {
        const { data: rows, error } = await admin.from('calls').select('*').or(`caller_id.eq.${userId},recipient_id.eq.${userId}`).order('started_at',{ascending:false}).limit(10);
        if (error) throw error;
        const call = (rows || []).find((r: AnyRow) => ['RINGING','CONNECTED'].includes(r.status) || Date.now() - new Date(r.started_at).getTime() < 120000);
        if (!call) return json({ status:'idle' });
        if (call.status === 'RINGING' && Date.now() - new Date(call.started_at).getTime() > 60000) {
          const now = new Date().toISOString();
          await admin.from('calls').update({ status:'ENDED', ended_at:now }).eq('id',call.id);
          await admin.from('call_history').update({ status:'MISSED', ended_at:now }).eq('call_id',call.id);
          return json({ status:'ended', callStatus:'MISSED', callId:call.id, callerEmail:email, recipientEmail:'', offerCandidates:[], answerCandidates:[] });
        }
        const { data: other } = await admin.from('profiles').select('email').eq('id', call.caller_id === userId ? call.recipient_id : call.caller_id).maybeSingle();
        const common = { callId:call.id, callerEmail:call.caller_id === userId ? email : (call.caller_email || ''), recipientEmail:call.recipient_id === userId ? email : (call.recipient_email || ''), callType:call.call_type, offerCandidates:call.caller_candidates || [], answerCandidates:call.recipient_candidates || [] };
        if (call.status === 'RINGING' && call.recipient_id === userId) return json({ ...common, status:'incoming', callerEmail:other?.email || '', signal:call.offer_signal });
        if (call.status === 'RINGING' && call.caller_id === userId) return json({ ...common, status:'ringing', recipientEmail:other?.email || '' });
        if (call.status === 'CONNECTED' && call.caller_id === userId) return json({ ...common, status:'connected', recipientEmail:other?.email || '', signal:call.answer_signal });
        if (call.status === 'CONNECTED' && call.recipient_id === userId) return json({ ...common, status:'active', callerEmail:other?.email || '' });
        return json({ ...common, status:'ended', callStatus:call.status });
      }
      case 'getRtcConfig': {
        const stun = (Deno.env.get('ECHAT_STUN_URLS') || 'stun:stun.l.google.com:19302').split(',').map(s=>s.trim()).filter(Boolean).map(url=>({urls:url}));
        const turns = (Deno.env.get('ECHAT_TURN_URLS') || '').split(',').map(s=>s.trim()).filter(Boolean);
        if (turns.length) {
          const username = Deno.env.get('ECHAT_TURN_USERNAME') || '';
          const credential = Deno.env.get('ECHAT_TURN_CREDENTIAL') || '';
          if (!username || !credential) return fail('TURN server URLs are configured but TURN credentials are missing.');
          stun.push({ urls:turns, username, credential });
        }
        return json({ status:'success', iceServers:stun, iceTransportPolicy:'all' });
      }
      case 'uploadChatFile':
      case 'uploadVoiceNote': {
        const base64 = String(payload.base64 || '');
        const mime = String(payload.mimeType || (functionName === 'uploadVoiceNote' ? 'audio/webm':'application/octet-stream')).split(';')[0].toLowerCase();
        const name = String(payload.fileName || (functionName === 'uploadVoiceNote' ? `voice-${crypto.randomUUID()}.webm` : 'attachment')).replace(/[\\/:*?"<>|]/g,'_').slice(0,100);
        const allowed = functionName === 'uploadVoiceNote'
          ? /^audio\/(webm|ogg|mp4|mpeg|wav)$/
          : /^(image\/(jpeg|png|gif|webp)|video\/(mp4|webm)|audio\/(webm|ogg|mp4|mpeg|wav)|application\/pdf|application\/vnd\.openxmlformats-officedocument\.(wordprocessingml\.document|spreadsheetml\.sheet)|application\/msword|application\/vnd\.ms-excel|text\/plain|application\/zip)$/;
        if (!allowed.test(mime)) return fail('This file type is not allowed.');
        const bytes = decodeBase64(base64);
        const max = functionName === 'uploadVoiceNote' ? 3_500_000 : 4_500_000;
        if (!bytes.length || bytes.length > max) return fail(`File is too large. Maximum size is ${Math.floor(max/1_000_000*10)/10} MB.`);
        const groupId = String(payload.groupId || '');
        if (groupId) {
          const { data: member } = await admin.from('group_members').select('id').eq('group_id',groupId).eq('member_id',userId).maybeSingle();
          if (!member) return fail('You are not a member of this group.');
        } else {
          const recipientId = await getUserIdByEmail(admin, String(payload.recipientEmail || '').toLowerCase());
          if (!recipientId || recipientId === userId) return fail('Choose a valid recipient.');
          const { data: blocked } = await admin.from('contacts').select('id').eq('owner_id',recipientId).eq('contact_id',userId).eq('is_blocked',true).maybeSingle();
          if (blocked) return fail('This user has blocked you.');
        }
        const ext = (name.split('.').pop() || mime.split('/')[1] || 'bin').replace(/[^a-z0-9]/gi,'').slice(0,8);
        const path = `${userId}/${crypto.randomUUID()}.${ext}`;
        const { error: uploadError } = await admin.storage.from(MEDIA_BUCKET).upload(path, bytes, { contentType:mime, upsert:false });
        if (uploadError) throw uploadError;
        return json({ status:'success', url:`storage://${path}`, fileId:path, fileName:name, mimeType:mime });
      }
      case 'exportTranscript': {
        const targetId = String(args[1] || '');
        const isGroup = bool(args[2]);
        let rows: AnyRow[] = [];
        if (isGroup) {
          const { data: member } = await admin.from('group_members').select('id').eq('group_id',targetId).eq('member_id',userId).maybeSingle();
          if (!member) return fail('Not a member of this group.');
          const { data, error } = await admin.from('group_messages').select('*').eq('group_id',targetId).order('sent_at').limit(5000); if (error) throw error; rows=data||[];
        } else {
          const targetUserId = await getUserIdByEmail(admin,targetId.toLowerCase());
          if (!targetUserId) return fail('Conversation partner not found.');
          const { data, error } = await admin.from('messages').select('*').or(`and(sender_id.eq.${userId},recipient_id.eq.${targetUserId}),and(sender_id.eq.${targetUserId},recipient_id.eq.${userId})`).order('sent_at').limit(5000); if (error) throw error; rows=data||[];
        }
        const lines = ['=== CHAT-E TRANSCRIPT EXPORT ===',''];
        for (const r of rows) {
          if (r.is_deleted || (r.scheduled_for && new Date(r.scheduled_for).getTime() > Date.now() && r.sender_id !== userId)) continue;
          const whoId = r.sender_id;
          const { data: senderProfile } = await admin.from('profiles').select('email').eq('id',whoId).maybeSingle();
          lines.push(`[${r.sent_at}] ${senderProfile?.email || 'Unknown'}: ${r.text || ''}`);
        }
        return json({ status:'success', transcript:lines.join('\n') });
      }
      case 'getAdminDashboard': {
        if (profile.role !== 'ADMIN') return fail('Administrator access is not configured for this account.',403);
        const [users,messages,reports] = await Promise.all([
          admin.from('profiles').select('*',{count:'exact',head:true}),
          admin.from('messages').select('*',{count:'exact',head:true}),
          admin.from('reports').select('*',{count:'exact',head:true}).eq('status','OPEN'),
        ]);
        if (users.error) throw users.error; if (messages.error) throw messages.error; if (reports.error) throw reports.error;
        return json({ status:'success', users:users.count||0, messages:messages.count||0, openReports:reports.count||0 });
      }
      default:
        return fail(`Unsupported Chat-E operation: ${functionName}`);
    }
  } catch (error) {
    // Log the complete error in Supabase Edge Function Logs for diagnosis.
    // Do not send raw database/provider details to the browser.
    console.error('CHAT-E FULL BACKEND ERROR:', error);

    const errorObject = error && typeof error === 'object'
      ? error as Record<string, unknown>
      : null;

    const message = error instanceof Error
      ? error.message
      : typeof error === 'string'
        ? error
        : String(
            errorObject?.message ||
            errorObject?.details ||
            errorObject?.hint ||
            'Unexpected server error.'
          );

    if (message === 'MFA_REQUIRED_EMAIL') {
      return fail('Complete email verification to continue.', 403);
    }

    if (message === 'MFA_REQUIRED_AUTHENTICATOR') {
      return fail('Complete Google Authenticator verification to continue.', 403);
    }

    console.error('CHAT-E ERROR MESSAGE:', message);
    return fail('Chat-E encountered a server error. Check the chat-api function logs.', 500);
  }
});

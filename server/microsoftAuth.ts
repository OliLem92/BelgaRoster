import crypto from 'node:crypto';

const STATE_TTL_MS = 10 * 60 * 1000;
const MAX_PENDING_STATES = 1000;
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const MAX_SESSIONS = 5000;

export interface PendingStateEntry {
  nonceHash: string;
  codeVerifier: string;
  expiresAt: number;
}

export interface MicrosoftSessionEntry {
  accessToken: string;
  refreshToken?: string;
  tokenExpiresAt: number;
  expiresAt: number;
  userEmail: string;
  userName: string;
}

const globalStore = globalThis as typeof globalThis & {
  __m365PendingStates?: Map<string, PendingStateEntry>;
  __m365Sessions?: Map<string, MicrosoftSessionEntry>;
};

const pendingStates = (globalStore.__m365PendingStates ??= new Map());
const sessions = (globalStore.__m365Sessions ??= new Map());

export const STATE_COOKIE_NAME = 'oauth_state_nonce';
export const SESSION_COOKIE_NAME = 'oauth_session';

export const MICROSOFT_SCOPES = [
  'openid',
  'profile',
  'email',
  'offline_access',
  'User.Read',
  'Mail.Read',
  'Mail.Send',
].join(' ');

export function getAppUrl(): string {
  const raw = process.env['APP_URL'] || 'http://localhost:3000';
  return raw.replace(/\/+$/, '');
}

export function getExpectedOrigin(): string {
  return new URL(getAppUrl()).origin;
}

export function isAllowedRequestOrigin(originHeader: string | undefined): boolean {
  return Boolean(originHeader && originHeader === getExpectedOrigin());
}

export function getRedirectUri(callbackPath = '/auth/callback'): string {
  return `${getAppUrl()}${callbackPath}`;
}

export function getMicrosoftTenantId(): string {
  const raw = (process.env['MICROSOFT_TENANT_ID'] || '').trim();
  return raw || 'organizations';
}

export function getMicrosoftClientConfig(): {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  configured: boolean;
} {
  const tenantId = getMicrosoftTenantId();
  const clientId = (process.env['MICROSOFT_CLIENT_ID'] || '').trim();
  const clientSecret = (process.env['MICROSOFT_CLIENT_SECRET'] || '').trim();
  return {
    tenantId,
    clientId,
    clientSecret,
    configured: Boolean(clientId && clientSecret),
  };
}

function sha256Hex(value: string): string {
  return crypto.createHash('sha256').update(value, 'utf8').digest('hex');
}

function base64UrlEncode(buf: Buffer): string {
  return buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

export function createOAuthState(): {
  state: string;
  nonce: string;
  codeVerifier: string;
  codeChallenge: string;
} {
  const now = Date.now();
  for (const [key, entry] of pendingStates.entries()) {
    if (entry.expiresAt <= now) pendingStates.delete(key);
  }
  while (pendingStates.size >= MAX_PENDING_STATES) {
    const oldestKey = pendingStates.keys().next().value;
    if (!oldestKey) break;
    pendingStates.delete(oldestKey);
  }

  const state = crypto.randomBytes(32).toString('hex');
  const nonce = crypto.randomBytes(32).toString('hex');
  const codeVerifier = base64UrlEncode(crypto.randomBytes(32));
  const codeChallenge = base64UrlEncode(crypto.createHash('sha256').update(codeVerifier).digest());

  pendingStates.set(state, {
    nonceHash: sha256Hex(nonce),
    codeVerifier,
    expiresAt: now + STATE_TTL_MS,
  });

  return { state, nonce, codeVerifier, codeChallenge };
}

export type ConsumeOAuthStateResult = {
  valid: boolean;
  reason?: 'missing_state' | 'missing_cookie' | 'unknown_or_expired_state' | 'nonce_mismatch';
  codeVerifier?: string;
};

export function consumeOAuthState(
  incomingState: string | undefined,
  cookieNonce: string | undefined
): ConsumeOAuthStateResult {
  if (!incomingState) return { valid: false, reason: 'missing_state' };
  if (!cookieNonce) return { valid: false, reason: 'missing_cookie' };
  const entry = pendingStates.get(incomingState);
  if (!entry) return { valid: false, reason: 'unknown_or_expired_state' };
  pendingStates.delete(incomingState);
  if (entry.expiresAt <= Date.now()) {
    return { valid: false, reason: 'unknown_or_expired_state' };
  }

  const expectedBuf = Buffer.from(entry.nonceHash, 'utf8');
  const actualBuf = Buffer.from(sha256Hex(cookieNonce), 'utf8');
  const match =
    expectedBuf.length === actualBuf.length && crypto.timingSafeEqual(expectedBuf, actualBuf);
  if (!match) return { valid: false, reason: 'nonce_mismatch' };

  return { valid: true, codeVerifier: entry.codeVerifier };
}

export function saveMicrosoftSession(
  sessionId: string,
  data: Omit<MicrosoftSessionEntry, 'expiresAt'>
): void {
  const now = Date.now();
  for (const [key, entry] of sessions.entries()) {
    if (entry.expiresAt <= now) sessions.delete(key);
  }
  while (sessions.size >= MAX_SESSIONS) {
    const oldestKey = sessions.keys().next().value;
    if (!oldestKey) break;
    sessions.delete(oldestKey);
  }
  sessions.set(sessionId, {
    ...data,
    expiresAt: now + SESSION_TTL_MS,
  });
}

export function getMicrosoftSession(sessionId: string | undefined): MicrosoftSessionEntry | null {
  if (!sessionId) return null;
  const entry = sessions.get(sessionId);
  if (!entry) return null;
  if (entry.expiresAt <= Date.now()) {
    sessions.delete(sessionId);
    return null;
  }
  return entry;
}

export function deleteMicrosoftSession(sessionId: string | undefined): void {
  if (sessionId) sessions.delete(sessionId);
}

export async function getValidMicrosoftAccessToken(
  sessionId: string | undefined
): Promise<{ accessToken: string; session: MicrosoftSessionEntry } | null> {
  const session = getMicrosoftSession(sessionId);
  if (!session) return null;

  if (session.tokenExpiresAt - Date.now() > 120_000) {
    return { accessToken: session.accessToken, session };
  }

  if (!session.refreshToken) {
    return session.tokenExpiresAt > Date.now()
      ? { accessToken: session.accessToken, session }
      : null;
  }

  const { tenantId, clientId, clientSecret, configured } = getMicrosoftClientConfig();
  if (!configured) return null;

  try {
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
    const resp = await fetch(tokenUrl, {
      method: 'POST',
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        grant_type: 'refresh_token',
        refresh_token: session.refreshToken,
        scope: MICROSOFT_SCOPES,
      }),
    });
    const data = (await resp.json()) as {
      access_token?: string;
      refresh_token?: string;
      expires_in?: number;
    };
    if (!resp.ok || !data.access_token) {
      return null;
    }
    const updated: MicrosoftSessionEntry = {
      ...session,
      accessToken: data.access_token,
      refreshToken: data.refresh_token || session.refreshToken,
      tokenExpiresAt: Date.now() + (Number(data.expires_in) || 3600) * 1000,
    };
    sessions.set(sessionId!, updated);
    return { accessToken: updated.accessToken, session: updated };
  } catch {
    return null;
  }
}

export function renderOAuthCallbackHtml(success: boolean, errorMessage?: string): string {
  const payload = success
    ? { type: 'OAUTH_AUTH_SUCCESS' }
    : { type: 'OAUTH_AUTH_ERROR', error: errorMessage || 'Authentication failed' };
  const safeJson = JSON.stringify(payload).replace(/</g, '\\u003c');
  const statusText = success
    ? 'Connexion Microsoft 365 réussie. Vous pouvez fermer cette fenêtre et revenir à BelgaRoster.'
    : 'Échec de la connexion Microsoft 365. Vous pouvez fermer cette fenêtre et réessayer.';

  return `<!doctype html>
<html lang="fr">
  <head><meta charset="utf-8" /><title>Microsoft 365 OAuth</title></head>
  <body style="font-family: system-ui, sans-serif; padding: 24px; color: #0f172a; line-height: 1.5; max-width: 560px; margin: 0 auto;">
    <p id="oauth-status" style="font-weight: 600; margin-bottom: 8px;">${statusText}</p>
    <p id="oauth-error-detail" style="color: #991b1b; font-size: 14px; background: #fef2f2; border: 1px solid #fecaca; border-radius: 8px; padding: 12px; display: none;"></p>
    <button type="button" onclick="window.close()" style="margin-top: 12px; padding: 8px 14px; font-size: 13px; border-radius: 6px; border: 1px solid #cbd5e1; background: #fff; cursor: pointer;">Fermer cette fenêtre</button>
    <script>
      (function () {
        var msg = ${safeJson};
        if (msg.type === 'OAUTH_AUTH_ERROR' && msg.error) {
          var detail = document.getElementById('oauth-error-detail');
          if (detail) {
            detail.textContent = msg.error;
            detail.style.display = 'block';
          }
        }
        if (window.opener && !window.opener.closed) {
          window.opener.postMessage(msg, window.location.origin);
          window.close();
        }
      })();
    </script>
  </body>
</html>`;
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function linkifyLineToHtml(line: string): string {
  const tokenRegex =
    /(https?:\/\/[^\s<>"']+)|([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,12})|(\bolivierlemaitre\.be\b(?:\/[^\s<>"']*)?)/gi;

  let out = '';
  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(line)) !== null) {
    if (match.index > lastIndex) {
      out += escapeHtml(line.slice(lastIndex, match.index));
    }

    const rawToken = match[0];
    const trailingMatch = /[.,;:!?\)\]]+$/.exec(rawToken);
    const cleanToken = trailingMatch ? rawToken.slice(0, -trailingMatch[0].length) : rawToken;
    const trailing = trailingMatch ? trailingMatch[0] : '';

    if (match[1]) {
      const href = escapeHtml(cleanToken);
      out += `<a href="${href}" target="_blank" rel="noopener noreferrer" style="color:#b91c1c;text-decoration:underline;">${escapeHtml(cleanToken)}</a>`;
    } else if (match[2]) {
      const href = `mailto:${escapeHtml(cleanToken)}`;
      out += `<a href="${href}" style="color:#b91c1c;text-decoration:underline;">${escapeHtml(cleanToken)}</a>`;
    } else {
      const href = `https://${escapeHtml(cleanToken)}`;
      out += `<a href="${href}" target="_blank" rel="noopener noreferrer" style="color:#b91c1c;text-decoration:underline;">${escapeHtml(cleanToken)}</a>`;
    }

    if (trailing) {
      out += escapeHtml(trailing);
    }

    lastIndex = tokenRegex.lastIndex;
  }

  if (lastIndex < line.length) {
    out += escapeHtml(line.slice(lastIndex));
  }

  return out;
}

export function formatEmailTextToHtml(plainText: string): string {
  const normalized = plainText.replace(/\r\n/g, '\n').trim();
  const paragraphs = normalized.split(/\n\s*\n+/);
  const htmlParagraphs = paragraphs.map((paragraph, idx) => {
    const linesHtml = paragraph.split('\n').map(linkifyLineToHtml).join('<br />');
    const marginBottom = idx === paragraphs.length - 1 ? '0' : '12px';
    return `<p style="margin:0 0 ${marginBottom} 0;">${linesHtml}</p>`;
  });

  return `<div style="font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;font-size:14px;line-height:1.55;color:#0f172a;">${htmlParagraphs.join('')}</div>`;
}

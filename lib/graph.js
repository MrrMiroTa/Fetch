// Microsoft Graph connector (signed-in access to YOUR OneDrive).
// Works with any sharing link to a file your Microsoft account can open,
// including the newer Personal links that refuse anonymous server downloads.

const MAX_FILE_BYTES = 30 * 1024 * 1024;
const TOKEN_URL = 'https://login.microsoftonline.com/consumers/oauth2/v2.0/token';

let tokenCache = null; // { accessToken, expiresAt }

function graphConfigured() {
  return Boolean(process.env.MS_CLIENT_ID && process.env.MS_REFRESH_TOKEN);
}

async function getAccessToken() {
  if (tokenCache && Date.now() < tokenCache.expiresAt - 60 * 1000) return tokenCache.accessToken;

  const body = new URLSearchParams({
    client_id: process.env.MS_CLIENT_ID,
    grant_type: 'refresh_token',
    refresh_token: process.env.MS_REFRESH_TOKEN,
    scope: 'Files.Read offline_access',
  });
  // Only needed if the Azure app was registered as a confidential "Web" app.
  if (process.env.MS_CLIENT_SECRET) body.set('client_secret', process.env.MS_CLIENT_SECRET);

  const response = await fetch(TOKEN_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body,
  });
  const json = await response.json().catch(() => ({}));
  if (!response.ok || !json.access_token) {
    throw new Error(
      `Microsoft sign-in failed (${json.error || response.status}): ${json.error_description || 'could not refresh the access token'}. ` +
      'Run "node scripts/get-refresh-token.js" again and update MS_REFRESH_TOKEN in Vercel.',
    );
  }
  tokenCache = { accessToken: json.access_token, expiresAt: Date.now() + (json.expires_in || 3600) * 1000 };
  return tokenCache.accessToken;
}

async function readBody(response) {
  const chunks = [];
  let total = 0;
  for await (const chunk of response.body) {
    total += chunk.length;
    if (total > MAX_FILE_BYTES) throw new Error('The workbook is larger than the 30 MB limit.');
    chunks.push(Buffer.from(chunk));
  }
  return Buffer.concat(chunks);
}

async function downloadViaGraph(sharingUrl) {
  const token = await getAccessToken();
  const encoded = 'u!' + Buffer.from(sharingUrl, 'utf8').toString('base64url');
  const graphUrl = `https://graph.microsoft.com/v1.0/shares/${encoded}/driveItem/content`;

  // Graph answers with a 302 to a pre-authenticated download URL.
  // Follow it manually so the bearer token is never sent to the file host.
  let response = await fetch(graphUrl, {
    redirect: 'manual',
    headers: { Authorization: `Bearer ${token}` },
  });

  if ([301, 302, 303, 307, 308].includes(response.status)) {
    const location = response.headers.get('location');
    if (!location) throw new Error('Microsoft Graph returned a redirect without a location.');
    response = await fetch(location, { redirect: 'follow' });
  }

  if (!response.ok) {
    let detail = '';
    try { detail = (await response.json()).error?.message || ''; } catch { /* ignore */ }
    throw new Error(`Microsoft Graph returned HTTP ${response.status}${detail ? `: ${detail}` : ''}.`);
  }

  const buffer = await readBody(response);
  if (!(buffer.length >= 4 && buffer[0] === 0x50 && buffer[1] === 0x4b)) {
    throw new Error('Microsoft Graph did not return an .xlsx file. Check that the link points to the workbook itself.');
  }
  return {
    buffer,
    sourceModifiedAt: response.headers.get('last-modified') || null,
    etag: response.headers.get('etag') || null,
    finalUrl: graphUrl,
  };
}

module.exports = { graphConfigured, downloadViaGraph };

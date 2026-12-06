// One-time helper: signs in to your personal Microsoft account (device-code flow)
// and prints the refresh token to store in Vercel as MS_REFRESH_TOKEN.
//
// Usage:  MS_CLIENT_ID=<your app id> node scripts/get-refresh-token.js

const clientId = process.env.MS_CLIENT_ID;
if (!clientId) {
  console.error('Set MS_CLIENT_ID first, e.g.  MS_CLIENT_ID=xxxxxxxx-xxxx... node scripts/get-refresh-token.js');
  process.exit(1);
}
const base = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const scope = 'Files.Read offline_access';

(async () => {
  const dc = await (await fetch(`${base}/devicecode`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: clientId, scope }),
  })).json();
  if (!dc.device_code) { console.error('Device code request failed:', dc); process.exit(1); }

  console.log('\n' + dc.message + '\n');

  const started = Date.now();
  while (Date.now() - started < dc.expires_in * 1000) {
    await new Promise(r => setTimeout(r, (dc.interval || 5) * 1000));
    const res = await fetch(`${base}/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        client_id: clientId,
        device_code: dc.device_code,
      }),
    });
    const json = await res.json();
    if (json.refresh_token) {
      console.log('SUCCESS. Add these in Vercel > Settings > Environment Variables:\n');
      console.log('MS_CLIENT_ID=' + clientId);
      console.log('MS_REFRESH_TOKEN=' + json.refresh_token + '\n');
      return;
    }
    if (json.error && json.error !== 'authorization_pending' && json.error !== 'slow_down') {
      console.error('Failed:', json.error, json.error_description);
      process.exit(1);
    }
  }
  console.error('Timed out waiting for sign-in.');
  process.exit(1);
})();

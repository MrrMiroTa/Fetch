const ExcelJS = require('exceljs');
const { graphConfigured, downloadViaGraph } = require('./graph');

const MAX_FILE_BYTES = 30 * 1024 * 1024;
const CACHE_MS = 15 * 1000;
const EXPECTED_HEADERS = [
  'No', 'Date', 'Electrician', 'User',
  'New Install', 'Maintenance', 'Reinstall', 'Province',
];

let cachedResult = null;
let cachedPromise = null;

function hostAllowed(hostname) {
  const host = String(hostname || '').toLowerCase().replace(/\.$/, '');
  const exact = new Set([
    '1drv.ms',
    'onedrive.live.com',
    'api.onedrive.com',
  ]);
  if (exact.has(host)) return true;

  // Personal OneDrive commonly redirects file downloads to these Microsoft
  // content hosts. Restrict redirects to known OneDrive/Microsoft domains.
  return [
    '.1drv.ms',
    '.1drv.com',
    '.files.1drv.com',
    '.onedrive.com',
    '.live.com',
    '.live.net',
    '.livefilestore.com',
    '.microsoftpersonalcontent.com',
    '.sharepoint.com',
    '.sharepointonline.com',
  ].some(suffix => host.endsWith(suffix));
}

function validateSharingUrl(rawUrl) {
  if (typeof rawUrl !== 'string' || !rawUrl.trim()) {
    throw new Error('Paste your OneDrive sharing link first.');
  }

  let parsed;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error('The sharing link is not a valid URL.');
  }

  if (parsed.protocol !== 'https:') {
    throw new Error('The OneDrive sharing link must begin with https://.');
  }
  if (!hostAllowed(parsed.hostname)) {
    throw new Error('This link does not look like a supported Personal OneDrive sharing link.');
  }
  if (parsed.username || parsed.password) {
    throw new Error('The sharing link must not contain a username or password.');
  }
  return parsed;
}

function addDownloadFlag(rawUrl) {
  const url = new URL(rawUrl);
  url.searchParams.set('download', '1');
  return url.toString();
}

function personalDownloadUrlFromResolvedLink(rawUrl) {
  let url;
  try {
    url = new URL(rawUrl);
  } catch {
    return null;
  }
  if (url.hostname.toLowerCase() !== 'onedrive.live.com') return null;

  const cid = url.searchParams.get('cid');
  const resid = url.searchParams.get('resid') || url.searchParams.get('id');
  if (!cid || !resid) return null;

  const download = new URL('https://onedrive.live.com/download');
  download.searchParams.set('cid', cid);
  download.searchParams.set('resid', resid);
  for (const key of ['authkey', 'redeem']) {
    const value = url.searchParams.get(key);
    if (value) download.searchParams.set(key, value);
  }
  return download.toString();
}

function directDownloadFromEmbedOrRedir(rawUrl) {
  let url;
  try { url = new URL(rawUrl); } catch { return null; }
  if (url.hostname.toLowerCase() !== 'onedrive.live.com') return null;
  if (!['/embed', '/redir', '/view.aspx'].includes(url.pathname.toLowerCase())) return null;
  const resid = url.searchParams.get('resid') || url.searchParams.get('id');
  if (!resid) return null;
  const download = new URL('https://onedrive.live.com/download');
  for (const key of ['cid', 'resid', 'authkey', 'redeem']) {
    const value = url.searchParams.get(key);
    if (value) download.searchParams.set(key, value);
  }
  if (!download.searchParams.get('resid')) download.searchParams.set('resid', resid);
  return download.toString();
}

function extractDownloadLinksFromHtml(html) {
  const source = String(html || '')
    .replace(/\\u0026/gi, '&')
    .replace(/\\\//g, '/')
    .replace(/&amp;/gi, '&')
    .replace(/\\x26/gi, '&');
  const candidates = [];
  const patterns = [
    /https?:[^\s"'<>\\]+(?:download\.aspx|\/download(?:\?|\/))[^\s"'<>\\]*/gi,
    /https?:[^\s"'<>\\]*microsoftpersonalcontent\.com[^\s"'<>\\]*/gi,
  ];
  for (const pattern of patterns) {
    for (const match of source.matchAll(pattern)) {
      const candidate = match[0].replace(/[),;]+$/, '');
      try {
        const parsed = new URL(candidate);
        if (parsed.protocol === 'https:' && hostAllowed(parsed.hostname)) candidates.push(parsed.toString());
      } catch {
        // Ignore malformed or incomplete links embedded in the page.
      }
    }
  }
  return [...new Set(candidates)];
}

async function readResponseBody(response, limitBytes = MAX_FILE_BYTES) {
  if (!response.body) throw new Error('OneDrive returned an empty response.');
  const chunks = [];
  let totalBytes = 0;
  for await (const chunk of response.body) {
    totalBytes += chunk.length;
    if (totalBytes > limitBytes) {
      await response.body.cancel().catch(() => {});
      throw new Error('The response from OneDrive is larger than the allowed size.');
    }
    chunks.push(Buffer.from(chunk));
  }
  return Buffer.concat(chunks);
}

async function fetchFollowingSafeRedirects(startUrl) {
  let currentUrl = startUrl;
  const redirectCodes = new Set([301, 302, 303, 307, 308]);
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 6000);

  try {
    for (let hop = 0; hop <= 8; hop += 1) {
      const parsed = new URL(currentUrl);
      if (parsed.protocol !== 'https:' || !hostAllowed(parsed.hostname)) {
        throw new Error(`OneDrive redirected to an unsupported Microsoft file host (${parsed.hostname}).`);
      }

      const response = await fetch(currentUrl, {
        method: 'GET',
        redirect: 'manual',
        signal: controller.signal,
        headers: {
          'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/octet-stream, text/html;q=0.9, */*;q=0.8',
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
          'Prefer': 'redeemSharingLinkIfNecessary',
        },
      });

      if (redirectCodes.has(response.status)) {
        const location = response.headers.get('location');
        if (!location) throw new Error('OneDrive returned a redirect without a download location.');
        currentUrl = new URL(location, currentUrl).toString();
        continue;
      }

      if (!response.ok) {
        if (response.status === 401 || response.status === 403) {
          throw new Error(`OneDrive returned HTTP ${response.status} for the anonymous download. This Personal OneDrive link may require sign-in even though it can be opened in the browser.`);
        }
        throw new Error(`OneDrive returned HTTP ${response.status}.`);
      }

      const contentLength = Number(response.headers.get('content-length') || 0);
      if (contentLength > MAX_FILE_BYTES) {
        throw new Error('The workbook is larger than the 30 MB limit.');
      }

      const contentType = response.headers.get('content-type') || 'unknown content type';
      const body = await readResponseBody(response);
      if (body.length >= 4 && body[0] === 0x50 && body[1] === 0x4b) {
        return {
          buffer: body,
          sourceModifiedAt: response.headers.get('last-modified') || null,
          etag: response.headers.get('etag') || null,
          finalUrl: currentUrl,
        };
      }

      // The short link may have resolved to the OneDrive viewer HTML rather
      // than the workbook bytes. Return it so download URLs can be discovered.
      if (/text\/html|application\/xhtml/i.test(contentType) || body.toString('utf8', 0, 100).toLowerCase().includes('<!doctype')) {
        return {
          html: body.toString('utf8'),
          finalUrl: currentUrl,
          sourceModifiedAt: response.headers.get('last-modified') || null,
          etag: response.headers.get('etag') || null,
        };
      }

      throw new Error(`The OneDrive link returned ${contentType}, not an .xlsx file. Make sure the sharing link allows downloading.`);
    }
    throw new Error('Too many redirects while resolving the OneDrive workbook.');
  } catch (error) {
    if (error.name === 'AbortError') throw new Error('The OneDrive request timed out.');
    throw error;
  } finally {
    clearTimeout(timer);
  }
}

async function downloadWorkbook(sharingUrl) {
  const parsed = validateSharingUrl(sharingUrl);
  const originalUrl = parsed.toString();
  const failures = [];
  const attempted = new Set();
  let resolvedPage = null;

  async function attempt(url) {
    if (!url || attempted.has(url)) return null;
    attempted.add(url);
    try {
      const result = await fetchFollowingSafeRedirects(url);
      if (result.buffer) return result;
      if (result.html) resolvedPage = result;
      return null;
    } catch (error) {
      failures.push(error.message);
      return null;
    }
  }

  // Preferred: signed-in access through Microsoft Graph (needs MS_CLIENT_ID and
  // MS_REFRESH_TOKEN). Works for links that refuse anonymous downloads.
  if (graphConfigured()) {
    try {
      return await downloadViaGraph(originalUrl);
    } catch (error) {
      failures.push(error.message);
    }
  }

  // Newer Personal OneDrive links commonly redirect from 1drv.ms to a
  // OneDrive viewer page. Try the direct download flag before the legacy API.
  // Embed / redir links can be rewritten straight to the download endpoint.
  const direct = directDownloadFromEmbedOrRedir(originalUrl);
  if (direct) {
    const hit = await attempt(direct);
    if (hit) return hit;
  }

  let result = await attempt(addDownloadFlag(originalUrl));
  if (result) return result;

  // Some link types only return file bytes when the original URL is opened.
  if (!resolvedPage) {
    result = await attempt(originalUrl);
    if (result) return result;
  }

  if (resolvedPage?.finalUrl) {
    const resolved = resolvedPage.finalUrl;
    if (new URL(resolved).hostname.toLowerCase() === 'onedrive.live.com') {
      result = await attempt(addDownloadFlag(resolved));
      if (result) return result;

      const legacyDownload = personalDownloadUrlFromResolvedLink(resolved);
      if (legacyDownload) {
        result = await attempt(legacyDownload);
        if (result) return result;
      }
    }

    for (const link of extractDownloadLinksFromHtml(resolvedPage.html)) {
      result = await attempt(link);
      if (result) return result;
    }
  }

  // Keep the documented personal OneDrive API as a final fallback. It can
  // return 401 for migrated/newer links, so it must not be the only method.
  const token = Buffer.from(originalUrl, 'utf8').toString('base64url');
  result = await attempt(`https://api.onedrive.com/v1.0/shares/u!${token}/root/content`);
  if (result) return result;

  const uniqueFailures = [...new Set(failures)];
  if (graphConfigured()) {
    throw new Error(`Signed-in (Microsoft Graph) download failed: ${uniqueFailures[0]}`);
  }
  const authFailure = uniqueFailures.find(message => /HTTP (401|403)/.test(message));
  if (authFailure) {
    throw new Error(
      `${authFailure} The current Personal OneDrive sharing link is not providing an anonymous .xlsx download to the connector. Check that Block download is off. If the link opens only in the signed-in browser and not in a private/incognito window, this link needs a Microsoft account sign-in (OAuth) connector instead of a public-link connector.`,
    );
  }

  throw new Error(
    `${uniqueFailures.join(' ')} Check that the link is an Anyone-with-the-link view link and that downloading is allowed.`,
  );
}

function unwrapCellValue(value) {
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if (Object.prototype.hasOwnProperty.call(value, 'result')) return value.result;
    if (Array.isArray(value.richText)) return value.richText.map(part => part.text || '').join('');
    if (value.text) return value.text;
  }
  return value;
}

function excelSerialToIsoDate(serial) {
  const milliseconds = Math.round((serial - 25569) * 86400 * 1000);
  const date = new Date(milliseconds);
  return Number.isNaN(date.getTime()) ? String(serial) : date.toISOString().slice(0, 10);
}

function normalizeCell(value, header) {
  value = unwrapCellValue(value);
  if (value === null || value === undefined || value === '') return '';

  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? '' : value.toISOString().slice(0, 10);
  }
  if (typeof value === 'number' && String(header).trim().toLowerCase() === 'date') {
    if (value > 20000 && value < 100000) return excelSerialToIsoDate(value);
  }
  if (typeof value === 'string') return value.trim();
  if (typeof value === 'object') return JSON.stringify(value);
  return value;
}

async function parseWorkbook(buffer) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const worksheet = workbook.worksheets.find(sheet => sheet.state === 'visible') || workbook.worksheets[0];
  if (!worksheet) throw new Error('The workbook does not contain a visible worksheet.');

  const headerRow = worksheet.getRow(1);
  const headers = [];
  for (let column = 1; column <= headerRow.cellCount; column += 1) {
    const raw = normalizeCell(headerRow.getCell(column).value, '');
    const name = String(raw || '').trim();
    if (name) headers.push({ name, column });
  }

  const headerLookup = new Map(headers.map(item => [item.name.toLowerCase(), item.name]));
  const missing = EXPECTED_HEADERS.filter(name => !headerLookup.has(name.toLowerCase()));
  if (missing.length) {
    throw new Error(`The first sheet is missing these columns: ${missing.join(', ')}.`);
  }

  const rows = [];
  for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber += 1) {
    const excelRow = worksheet.getRow(rowNumber);
    const record = {};
    let hasValue = false;

    for (const header of headers) {
      const canonical = headerLookup.get(header.name.toLowerCase());
      const value = normalizeCell(excelRow.getCell(header.column).value, canonical);
      record[canonical] = value;
      if (value !== '') hasValue = true;
    }

    if (hasValue) {
      for (const field of EXPECTED_HEADERS) {
        if (!(field in record)) record[field] = '';
      }
      rows.push(record);
    }
  }

  return { sheetName: worksheet.name, columns: EXPECTED_HEADERS, rows };
}

async function getWorkbookData({ sharingUrl, force = false } = {}) {
  const parsedUrl = validateSharingUrl(sharingUrl);
  const normalizedUrl = parsedUrl.toString();
  const now = Date.now();

  if (!force && cachedResult && cachedResult.url === normalizedUrl && now - cachedResult.cachedAt < CACHE_MS) {
    return cachedResult.data;
  }
  if (!force && cachedPromise && cachedPromise.url === normalizedUrl) return cachedPromise.promise;

  const promise = (async () => {
    const downloaded = await downloadWorkbook(normalizedUrl);
    const parsed = await parseWorkbook(downloaded.buffer);
    const data = {
      success: true,
      ...parsed,
      totalRows: parsed.rows.length,
      refreshedAt: new Date().toISOString(),
      sourceModifiedAt: downloaded.sourceModifiedAt,
      etag: downloaded.etag,
      refreshEverySeconds: 30,
    };
    cachedResult = { url: normalizedUrl, data, cachedAt: Date.now() };
    return data;
  })();

  cachedPromise = { url: normalizedUrl, promise };
  try {
    return await promise;
  } finally {
    if (cachedPromise?.promise === promise) cachedPromise = null;
  }
}

module.exports = { getWorkbookData, parseWorkbook, validateSharingUrl };

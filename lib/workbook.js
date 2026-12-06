const ExcelJS = require('exceljs');

const MAX_FILE_BYTES = 30 * 1024 * 1024;
const CACHE_MS = 15 * 1000;
const EXPECTED_HEADERS = [
  'No', 'Date', 'Electrician', 'User',
  'New Install', 'Maintenance', 'Reinstall', 'Province',
];

let cachedResult = null;
let cachedPromise = null;

function hostAllowed(hostname) {
  const host = String(hostname || '').toLowerCase();
  const exact = new Set(['1drv.ms', 'onedrive.live.com', 'api.onedrive.com', 'sharepoint.com']);
  if (exact.has(host)) return true;
  return [
    '.sharepoint.com', '.1drv.com', '.onedrive.com', '.live.com',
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
    throw new Error('This link does not look like a supported OneDrive or SharePoint link.');
  }
  if (parsed.username || parsed.password) {
    throw new Error('The sharing link must not contain a username or password.');
  }
  return parsed;
}

function makeCandidates(sharingUrl) {
  const parsed = validateSharingUrl(sharingUrl);
  const token = Buffer.from(parsed.toString(), 'utf8').toString('base64url');
  const directDownload = new URL(parsed.toString());
  directDownload.searchParams.set('download', '1');

  return [
    `https://api.onedrive.com/v1.0/shares/u!${token}/root/content`,
    directDownload.toString(),
  ];
}

async function fetchFollowingSafeRedirects(startUrl) {
  let currentUrl = startUrl;
  const redirectCodes = new Set([301, 302, 303, 307, 308]);
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 20000);

  try {
    for (let hop = 0; hop <= 7; hop += 1) {
      const parsed = new URL(currentUrl);
      if (parsed.protocol !== 'https:' || !hostAllowed(parsed.hostname)) {
        throw new Error('OneDrive redirected to an unsupported host.');
      }

      const response = await fetch(currentUrl, {
        method: 'GET',
        redirect: 'manual',
        signal: controller.signal,
        headers: {
          'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/octet-stream, */*',
          'User-Agent': 'ElectricianOneDriveDashboard/1.0',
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
        throw new Error(`OneDrive returned HTTP ${response.status}.`);
      }

      const contentLength = Number(response.headers.get('content-length') || 0);
      if (contentLength > MAX_FILE_BYTES) {
        throw new Error('The workbook is larger than the 30 MB limit.');
      }

      const chunks = [];
      let totalBytes = 0;
      if (!response.body) throw new Error('OneDrive returned an empty response.');
      for await (const chunk of response.body) {
        totalBytes += chunk.length;
        if (totalBytes > MAX_FILE_BYTES) {
          await response.body.cancel().catch(() => {});
          throw new Error('The workbook is larger than the 30 MB limit.');
        }
        chunks.push(Buffer.from(chunk));
      }

      const buffer = Buffer.concat(chunks);
      if (buffer.length < 4 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
        const contentType = response.headers.get('content-type') || 'unknown content type';
        throw new Error(`The link returned ${contentType}, not an .xlsx file. It may require sign-in or download permission.`);
      }

      return {
        buffer,
        sourceModifiedAt: response.headers.get('last-modified') || null,
        etag: response.headers.get('etag') || null,
      };
    }
    throw new Error('Too many redirects while downloading the OneDrive workbook.');
  } catch (error) {
    if (error.name === 'AbortError') throw new Error('The OneDrive request timed out.');
    throw error;
  } finally {
    clearTimeout(timer);
  }
}

async function downloadWorkbook(sharingUrl) {
  const candidates = makeCandidates(sharingUrl);
  const failures = [];

  for (const candidate of candidates) {
    try {
      return await fetchFollowingSafeRedirects(candidate);
    } catch (error) {
      failures.push(error.message);
    }
  }

  throw new Error(
    `${failures.join(' ')} Check that the link is set to “Anyone with the link can view” and that downloading is allowed.`,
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

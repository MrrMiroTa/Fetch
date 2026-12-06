const { getWorkbookData } = require('../lib/workbook');

module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');

  // Allow a GET health check when /api/data is opened directly in a browser.
  if (req.method === 'GET') {
    res.setHeader('Allow', 'GET, POST');
    return res.status(200).json({ success: true, message: 'API is online. Use POST to connect a OneDrive workbook.' });
  }

  if (req.method !== 'POST') {
    res.setHeader('Allow', 'GET, POST');
    return res.status(405).json({ success: false, error: `Method ${req.method} is not supported. The data endpoint expects POST.` });
  }

  try {
    let body = req.body || {};
    if (typeof body === 'string') {
      try { body = JSON.parse(body); } catch { body = {}; }
    }
    const { shareUrl, force } = body;
    const data = await getWorkbookData({ sharingUrl: shareUrl, force: force === true });
    res.setHeader('Cache-Control', 'no-store, max-age=0');
    return res.status(200).json(data);
  } catch (error) {
    return res.status(400).json({ success: false, error: error.message });
  }
};

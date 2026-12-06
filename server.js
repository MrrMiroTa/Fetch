require('dotenv').config();
const express = require('express');
const path = require('path');
const { getWorkbookData } = require('./lib/workbook');

const app = express();
const port = Number(process.env.PORT || 3000);

app.disable('x-powered-by');
app.use(express.json({ limit: '16kb' }));

app.use(express.static(path.join(__dirname, 'public'), { extensions: ['html'] }));

// A browser visit to /api/data uses GET; return a small health response instead of 405.
app.get('/api/data', (_req, res) => {
  res.set('Cache-Control', 'no-store, max-age=0');
  res.json({ success: true, message: 'API is online. Use POST to connect a OneDrive workbook.' });
});

app.post('/api/data', async (req, res) => {
  try {
    const { shareUrl, force } = req.body || {};
    const data = await getWorkbookData({ sharingUrl: shareUrl, force: force === true });
    res.set('Cache-Control', 'no-store, max-age=0');
    res.json(data);
  } catch (error) {
    res.status(400).json({ success: false, error: error.message });
  }
});

app.use((_req, res) => res.status(404).send('Not found'));

app.listen(port, () => {
  console.log(`Electrician dashboard running at http://localhost:${port}`);
});

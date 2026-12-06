module.exports = function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');
  res.setHeader('Allow', 'GET, HEAD');
  if (req.method !== 'GET' && req.method !== 'HEAD') {
    return res.status(405).json({ success: false, error: 'Use GET for this health check.' });
  }
  return res.status(200).json({
    success: true,
    service: 'electrician-onedrive-mini',
    message: 'Vercel serverless functions are deployed.'
  });
};

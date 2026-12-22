const { loadDailyData, setCors, checkApiKey } = require('./_sheets');

module.exports = async (req, res) => {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'GET') return res.status(405).json({ error: 'Method not allowed' });
  if (!checkApiKey(req)) return res.status(401).json({ error: 'Unauthorized API Key' });

  try {
    const { date, sheet } = req.query;
    const data = await loadDailyData(date, sheet);
    return res.status(200).json({
      success: true,
      ...data,
      fetchedAt: new Date().toISOString()
    });
  } catch (err) {
    console.error('[dashboard error]', err);
    return res.status(400).json({
      success: false,
      error: err.message || 'Failed to load cash balance data.'
    });
  }
};

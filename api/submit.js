const { updateCashCell, setCors, checkApiKey } = require('./_sheets');

module.exports = async (req, res) => {
  setCors(res);
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });
  if (!checkApiKey(req)) return res.status(401).json({ error: 'Unauthorized API Key' });

  try {
    const { date, slotIndex, showroom, amount, sheet } = req.body || {};
    if (!showroom || amount === undefined || amount === null || amount === '') {
      return res.status(400).json({ success: false, error: 'Showroom and amount are required.' });
    }

    const result = await updateCashCell({ date, slotIndex, showroom, amount, sheet });
    return res.status(200).json(result);
  } catch (err) {
    console.error('[submit error]', err);
    return res.status(400).json({
      success: false,
      error: err.message || 'Failed to submit cash balance.'
    });
  }
};

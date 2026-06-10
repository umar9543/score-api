/**
 * scorecard.js — Routes for OneDrive + Local connections
 */

const express = require('express');
const router  = express.Router();
const watcher = require('../watcher');

// ─────────────────────────────────────────────────────────────────────────────
// CONNECT — One-time setup
// ─────────────────────────────────────────────────────────────────────────────

/**
 * POST /api/connect
 *
 * Option A — OneDrive / SharePoint:
 *   { companyId, companyName, sourceType: "onedrive", shareLink: "https://1drv.ms/..." }
 *
 * Option B — Local / Network path:
 *   { companyId, companyName, sourceType: "local", filePath: "C:\\path\\scorecard.xlsx" }
 */
router.post('/connect', async (req, res) => {
  const { companyId, companyName, sourceType, shareLink, filePath } = req.body;

  if (!companyId || !companyName || !sourceType) {
    return res.status(400).json({
      success: false,
      error:   'Required fields: companyId, companyName, sourceType',
      examples: {
        onedrive: { companyId: 'conrad', companyName: 'Conrad Electronic', sourceType: 'onedrive', shareLink: 'https://1drv.ms/x/s!xxx' },
        local:    { companyId: 'conrad', companyName: 'Conrad Electronic', sourceType: 'local',    filePath:  'C:\\path\\scorecard.xlsx'  },
      },
    });
  }

  const id = companyId.toLowerCase().trim().replace(/\s+/g, '-');

  try {
    if (sourceType === 'onedrive') {
      if (!shareLink) return res.status(400).json({ success: false, error: 'shareLink is required for onedrive sourceType' });

      // Connect async (download can take a few seconds)
      watcher.connectOneDrive(id, companyName, shareLink)
        .then(() => console.log(`[${id}] OneDrive connection established`))
        .catch(e => console.error(`[${id}] Connection error:`, e.message));

      // Respond immediately — processing happens in background
      return res.json({
        success:     true,
        message:     `${companyName} connecting to OneDrive... Data will be ready in ~10 seconds.`,
        companyId:   id,
        sourceType:  'onedrive',
        shareLink,
        pollEvery:   `${process.env.POLL_MINUTES || 5} minutes`,
        checkStatus: `GET /api/${id}/summary`,
        endpoints: {
          results:  `/api/${id}/results`,
          summary:  `/api/${id}/summary`,
          supplier: `/api/${id}/supplier/:vendorNo`,
          tier:     `/api/${id}/tier/strategic`,
        },
        note: 'API will auto-check for Excel changes every 5 minutes. If file changes on OneDrive, dashboard updates automatically.',
      });

    } else if (sourceType === 'local') {
      if (!filePath) return res.status(400).json({ success: false, error: 'filePath is required for local sourceType' });

      const entry = watcher.connectLocal(id, companyName, filePath);
      setTimeout(() => {
        const e = watcher.getData(id);
        res.json({
          success:        true,
          message:        `${companyName} connected (local file watcher active).`,
          companyId:      id,
          sourceType:     'local',
          filePath,
          totalSuppliers: e?.data?.summary?.totalSuppliers || 'processing...',
          note:           'API watches this file. Any save to the Excel will auto-refresh within 2-3 seconds.',
        });
      }, 3000);

    } else {
      res.status(400).json({ success: false, error: 'sourceType must be "onedrive" or "local"' });
    }

  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ─────────────────────────────────────────────────────────────────────────────
// DATA ENDPOINTS
// ─────────────────────────────────────────────────────────────────────────────

router.get('/connections', (req, res) => {
  res.json({ success: true, connections: watcher.listAll() });
});

router.get('/health', (req, res) => {
  const all = watcher.listAll();
  res.json({ success: true, status: 'online', companies: all.length, connections: all.map(c => ({ id: c.companyId, status: c.status, source: c.sourceType })) });
});

router.get('/:companyId/results', (req, res) => {
  const entry = watcher.getData(req.params.companyId);
  if (!entry) return res.status(404).json({ success: false, error: `"${req.params.companyId}" not connected. POST /api/connect first.` });
  if (entry.status === 'connecting' || entry.status === 'processing') return res.status(202).json({ success: false, status: entry.status, message: 'Data is loading. Try again in a few seconds.' });
  if (entry.error) return res.status(500).json({ success: false, error: entry.error });
  res.json({ success: true, ...entry.data });
});

router.get('/:companyId/summary', (req, res) => {
  const entry = watcher.getData(req.params.companyId);
  if (!entry?.data) return res.status(entry ? 202 : 404).json({ success: false, status: entry?.status || 'not_found', message: entry ? 'Still loading...' : 'Not connected.' });
  const { companyId, companyName, sourceType, lastUpdated, nextRefreshIn, summary, tierDistribution, topSuppliers, bottomSuppliers } = entry.data;
  res.json({ success: true, companyId, companyName, sourceType, lastUpdated, nextRefreshIn, summary, tierDistribution, topSuppliers, bottomSuppliers });
});

router.get('/:companyId/supplier/:vendorNo', (req, res) => {
  const entry = watcher.getData(req.params.companyId);
  if (!entry?.data) return res.status(404).json({ success: false, error: 'Not connected or loading.' });
  const supplier = entry.data.suppliers.find(s => s.vendorNo === req.params.vendorNo);
  if (!supplier) return res.status(404).json({ success: false, error: `Supplier ${req.params.vendorNo} not found.` });
  res.json({ success: true, supplier });
});

router.get('/:companyId/tier/:tierName', (req, res) => {
  const map = { strategic: 'Strategic Partner', preferred: 'Preferred Supplier', approved: 'Approved Supplier', atrisk: 'At Risk' };
  const tier = map[req.params.tierName.toLowerCase()];
  if (!tier) return res.status(400).json({ success: false, error: 'Use: strategic | preferred | approved | atrisk' });
  const entry = watcher.getData(req.params.companyId);
  if (!entry?.data) return res.status(404).json({ success: false, error: 'Not connected or loading.' });
  const suppliers = entry.data.suppliers.filter(s => s.tier === tier);
  res.json({ success: true, tier, count: suppliers.length, suppliers });
});

router.delete('/:companyId/disconnect', (req, res) => {
  watcher.disconnect(req.params.companyId);
  res.json({ success: true, message: `${req.params.companyId} disconnected.` });
});

module.exports = router;

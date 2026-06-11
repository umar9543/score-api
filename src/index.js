/**
 * index.js — Scorecard API (Zero Data Retention / Fully Stateless Mode)
 *
 * ✅ ZDR: No Excel files, hash files, or connections are ever written to disk.
 *         All data lives exclusively in RAM. On server restart, connections
 *         are lost — callers must re-POST /api/connect.
 */

require('dotenv').config();
const express = require('express');
const cors    = require('cors');

const app  = express();
const PORT = process.env.PORT || 5000;

app.use(cors());
app.use(express.json());

// ✅ ZDR: No restoreConnections() — fully stateless on startup

// ── Routes ────────────────────────────────────────────────────────────────────
app.use('/api', require('./routes/scorecard'));

app.get('/', (req, res) => {
  res.json({
    name:    'Supplier Scorecard API — Zero Data Retention Mode',
    version: '4.0.0',
    status:  'running',
    zdr:     'Fully Stateless — no Excel files or hashes are written to disk. All data is held in RAM only.',
    howToConnect: {
      method: 'POST /api/connect',
      body: {
        companyId:   'conrad',
        companyName: 'Conrad Electronic',
        sourceType:  'onedrive',
        shareLink:   'https://drive.google.com/file/d/YOUR_FILE_ID/view',
      },
      thenAccess: 'GET /api/conrad/results',
    },
    note: 'On server restart, all connections are cleared. Re-POST /api/connect to reconnect.',
  });
});

app.use((req, res) => res.status(404).json({ success: false, error: `${req.method} ${req.path} not found` }));
app.use((err, req, res, next) => res.status(500).json({ success: false, error: err.message }));

app.listen(PORT, () => {
  console.log('');
  console.log(`  ✅ Scorecard API v4.0 — Zero Data Retention Mode`);
  console.log(`  🌐 Running at http://localhost:${PORT}`);
  console.log('');
  console.log('  🔒 ZDR Guarantees:');
  console.log('     • No Excel files written to disk');
  console.log('     • No hash files written to disk');
  console.log('     • No connections.json written to disk');
  console.log('     • All data held in RAM — purged on server restart');
  console.log('');
  console.log('  📡 How it works:');
  console.log('     1. POST /api/connect  { companyId, companyName, sourceType, shareLink }');
  console.log('     2. API downloads Excel into RAM, parses it, scores it');
  console.log('     3. Raw Excel buffer is immediately released after scoring');
  console.log('     4. Only computed scorecard JSON is held in memory');
  console.log('     5. Dashboard always shows live data');
  console.log('');
});

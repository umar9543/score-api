/**
 * index.js — Scorecard API (Live Connection Mode)
 * Works like Power BI — watches Excel on disk, auto-refreshes on change.
 */

require('dotenv').config();
const express = require('express');
const cors    = require('cors');
const watcher = require('./watcher');

const app  = express();
const PORT = process.env.PORT || 5000;

app.use(cors());
app.use(express.json());

// ── Restore connections from last session ─────────────────────────────────────
watcher.restoreConnections();

// ── Routes ────────────────────────────────────────────────────────────────────
app.use('/api', require('./routes/scorecard'));

app.get('/', (req, res) => {
  res.json({
    name:    'Supplier Scorecard API — Live Connection',
    version: '3.0.0',
    status:  'running',
    concept: 'Like Power BI — connect Excel file path once, data stays live automatically',
    howToConnect: {
      method: 'POST /api/connect',
      body: {
        companyId:   'conrad',
        companyName: 'Conrad Electronic',
        filePath:    'C:\\Users\\user\\Documents\\Supplier Performance Measurement.xlsx',
      },
      thenAccess: 'GET /api/conrad/results',
    },
  });
});

app.use((req, res) => res.status(404).json({ success: false, error: `${req.method} ${req.path} not found` }));
app.use((err, req, res, next) => res.status(500).json({ success: false, error: err.message }));

app.listen(PORT, () => {
  console.log('');
  console.log(`  ✅ Scorecard API v3.0 — Live Connection Mode`);
  console.log(`  🌐 Running at http://localhost:${PORT}`);
  console.log('');
  console.log('  📡 How it works (like Power BI):');
  console.log('     1. POST /api/connect  { companyId, companyName, filePath }');
  console.log('     2. API watches the Excel file on disk');
  console.log('     3. Company edits Excel → API auto-refreshes within 2-3 sec');
  console.log('     4. Dashboard always shows live data');
  console.log('');
});

/**
 * watcher.js — Unified Live Connection Manager
 *
 * Supports TWO source types:
 *   1. "onedrive"  — polls OneDrive/SharePoint share link every N minutes
 *   2. "local"     — watches local/network file path with chokidar (dev/on-premise)
 *
 * Works like Power BI:
 *   - Connect once → auto-refresh when data changes
 *   - Dashboard always serves from memory (instant response)
 */

const fs           = require('fs');
const path         = require('path');
const chokidar     = require('chokidar');
const { downloadExcel }  = require('./downloader');
const { parseWorkbook }  = require('./engine/parser');
const { gradeSupplier }  = require('./engine/grader');
const { calcScores }     = require('./engine/scorer');

const CONN_FILE    = path.join(__dirname, '../connections.json');
const POLL_INTERVAL_MS = (process.env.POLL_MINUTES || 5) * 60 * 1000; // default 5 min

// In-memory store: { companyId: { meta, data, error, timer, watcher } }
const store = {};

// ── Core: Process Excel file → build dashboard data ──────────────────────────
function processFile(companyId, filePath) {
  const entry = store[companyId];
  if (!entry) return;

  console.log(`[${companyId}] 🔄 Processing Excel...`);
  entry.status = 'processing';

  try {
    const lookups   = parseWorkbook(filePath);
    const vendors   = lookups.results;
    if (!vendors.length) throw new Error('No suppliers found in Excel.');

    const suppliers = vendors.map((v) => {
      const { grades, dataWarnings } = gradeSupplier(v.vendorNo, lookups);
      const { pillars, totalScore, tier } = calcScores(grades);
      return { vendorNo: v.vendorNo, vendorName: v.vendorName, team: v.team, tier, totalScore, pillars, grades, dataWarnings };
    });

    suppliers.sort((a, b) => b.totalScore - a.totalScore);

    const total = suppliers.length;
    const summary = {
      totalSuppliers:     total,
      strategicPartners:  suppliers.filter(s => s.tier === 'Strategic Partner').length,
      preferredSuppliers: suppliers.filter(s => s.tier === 'Preferred Supplier').length,
      approvedSuppliers:  suppliers.filter(s => s.tier === 'Approved Supplier').length,
      atRisk:             suppliers.filter(s => s.tier === 'At Risk').length,
      avgScore:           parseFloat((suppliers.reduce((s, x) => s + x.totalScore, 0) / total).toFixed(2)),
      topScore:           suppliers[0]?.totalScore || 0,
      bottomScore:        suppliers[total - 1]?.totalScore || 0,
    };

    const tierDistribution = [
      { tier: 'Strategic Partner',  count: summary.strategicPartners,  pct: +((summary.strategicPartners  / total * 100).toFixed(1)) },
      { tier: 'Preferred Supplier', count: summary.preferredSuppliers, pct: +((summary.preferredSuppliers / total * 100).toFixed(1)) },
      { tier: 'Approved Supplier',  count: summary.approvedSuppliers,  pct: +((summary.approvedSuppliers  / total * 100).toFixed(1)) },
      { tier: 'At Risk',            count: summary.atRisk,             pct: +((summary.atRisk             / total * 100).toFixed(1)) },
    ];

    entry.data = {
      companyId,
      companyName:      entry.meta.companyName,
      sourceType:       entry.meta.sourceType,
      lastUpdated:      new Date().toISOString(),
      nextRefreshIn:    entry.meta.sourceType === 'onedrive' ? `${process.env.POLL_MINUTES || 5} minutes` : 'on file change',
      summary,
      tierDistribution,
      topSuppliers:    suppliers.slice(0, 10),
      bottomSuppliers: suppliers.slice(-5).reverse(),
      suppliers,
    };

    entry.error  = null;
    entry.status = 'live';
    console.log(`[${companyId}] ✅ ${total} suppliers processed. Avg: ${summary.avgScore}`);

  } catch (err) {
    entry.error  = err.message;
    entry.status = 'error';
    console.error(`[${companyId}] ❌ Error:`, err.message);
  }
}

// ── OneDrive / SharePoint: poll on schedule ───────────────────────────────────
async function pollOneDrive(companyId) {
  const entry = store[companyId];
  if (!entry) return;

  try {
    const { filePath, changed } = await downloadExcel(companyId, entry.meta.shareLink);
    if (changed || !entry.data) {  // always process if data not yet loaded (e.g. after restart)
      processFile(companyId, filePath);
    }
    entry.meta.lastPolled = new Date().toISOString();
  } catch (err) {
    entry.error  = err.message;
    entry.status = 'error';
    console.error(`[${companyId}] ❌ Poll failed:`, err.message);
  }
}

// ── Local / Network file: watch with chokidar ─────────────────────────────────
function watchLocalFile(companyId, filePath) {
  const w = chokidar.watch(filePath, {
    persistent: true, ignoreInitial: true,
    awaitWriteFinish: { stabilityThreshold: 2000, pollInterval: 500 },
  });
  w.on('change', () => {
    console.log(`[${companyId}] 📝 File changed on disk. Auto-refreshing...`);
    processFile(companyId, filePath);
  });
  w.on('unlink', () => {
    store[companyId].error  = 'File was deleted from disk.';
    store[companyId].status = 'error';
  });
  return w;
}

// ─────────────────────────────────────────────────────────────────────────────
// PUBLIC API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Connect via OneDrive / SharePoint share link.
 */
async function connectOneDrive(companyId, companyName, shareLink) {
  // Stop existing if reconnecting
  _cleanup(companyId);

  store[companyId] = {
    meta:   { companyId, companyName, sourceType: 'onedrive', shareLink, connectedAt: new Date().toISOString(), lastPolled: null },
    data:   null, error: null, status: 'connecting', timer: null, watcher: null,
  };

  // Initial download + process
  await pollOneDrive(companyId);

  // Schedule polling every N minutes
  const timer = setInterval(() => pollOneDrive(companyId), POLL_INTERVAL_MS);
  store[companyId].timer = timer;

  console.log(`[${companyId}] ⏰ Polling every ${process.env.POLL_MINUTES || 5} min: ${shareLink}`);
  saveConnections();
  return store[companyId];
}

/**
 * Connect via local / network file path.
 */
function connectLocal(companyId, companyName, filePath) {
  _cleanup(companyId);

  if (!fs.existsSync(filePath)) throw new Error(`File not found: ${filePath}`);

  store[companyId] = {
    meta:   { companyId, companyName, sourceType: 'local', filePath, connectedAt: new Date().toISOString() },
    data:   null, error: null, status: 'connecting', timer: null, watcher: null,
  };

  processFile(companyId, filePath);
  store[companyId].watcher = watchLocalFile(companyId, filePath);
  saveConnections();
  return store[companyId];
}

function getData(companyId)  { return store[companyId] || null; }
function listAll()           { return Object.values(store).map(_summary); }

function _summary(e) {
  return {
    companyId:   e.meta.companyId,
    companyName: e.meta.companyName,
    sourceType:  e.meta.sourceType,
    shareLink:   e.meta.shareLink   || null,
    filePath:    e.meta.filePath    || null,
    connectedAt: e.meta.connectedAt,
    lastUpdated: e.data?.lastUpdated || null,
    lastPolled:  e.meta.lastPolled   || null,
    status:      e.status,
    suppliers:   e.data?.summary?.totalSuppliers || 0,
    error:       e.error || null,
  };
}

function _cleanup(companyId) {
  const e = store[companyId];
  if (!e) return;
  if (e.timer)   clearInterval(e.timer);
  if (e.watcher) e.watcher.close();
  delete store[companyId];
}

function disconnect(companyId) { _cleanup(companyId); saveConnections(); }

// ── Persist connections (survive server restart) ──────────────────────────────
function saveConnections() {
  const data = Object.values(store).map(e => e.meta);
  fs.writeFileSync(CONN_FILE, JSON.stringify(data, null, 2));
}

async function restoreConnections() {
  if (!fs.existsSync(CONN_FILE)) return;
  try {
    const saved = JSON.parse(fs.readFileSync(CONN_FILE, 'utf-8'));
    console.log(`[startup] Restoring ${saved.length} connection(s)...`);
    for (const c of saved) {
      if (c.sourceType === 'onedrive') {
        await connectOneDrive(c.companyId, c.companyName, c.shareLink).catch(e =>
          console.error(`[startup] Failed to restore ${c.companyId}:`, e.message)
        );
      } else if (c.sourceType === 'local' && fs.existsSync(c.filePath)) {
        connectLocal(c.companyId, c.companyName, c.filePath);
      }
    }
  } catch (e) {
    console.error('[startup] Failed to restore:', e.message);
  }
}

module.exports = { connectOneDrive, connectLocal, getData, listAll, disconnect, saveConnections, restoreConnections };

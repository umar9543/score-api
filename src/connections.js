/**
 * connections.js
 * Manages company ↔ Excel file connections.
 * Stored in connections.json — no database needed.
 */

const fs   = require('fs');
const path = require('path');

const CONNECTIONS_FILE = path.join(__dirname, '../../uploads/connections.json');
const UPLOADS_DIR      = path.join(__dirname, '../../uploads');

// Ensure uploads directory exists
if (!fs.existsSync(UPLOADS_DIR)) {
  fs.mkdirSync(UPLOADS_DIR, { recursive: true });
}

// Load connections from disk
function loadConnections() {
  if (!fs.existsSync(CONNECTIONS_FILE)) return {};
  try {
    return JSON.parse(fs.readFileSync(CONNECTIONS_FILE, 'utf-8'));
  } catch {
    return {};
  }
}

// Save connections to disk
function saveConnections(connections) {
  fs.writeFileSync(CONNECTIONS_FILE, JSON.stringify(connections, null, 2));
}

// Register a new company connection
function connect(companyId, companyName, filePath) {
  const connections = loadConnections();
  connections[companyId] = {
    companyId,
    companyName,
    filePath,
    connectedAt: connections[companyId]?.connectedAt || new Date().toISOString(),
    updatedAt:   new Date().toISOString(),
  };
  saveConnections(connections);
  return connections[companyId];
}

// Get connection for a company
function getConnection(companyId) {
  const connections = loadConnections();
  return connections[companyId] || null;
}

// List all connections
function listConnections() {
  return Object.values(loadConnections());
}

// Check if company exists
function exists(companyId) {
  return !!getConnection(companyId);
}

module.exports = { connect, getConnection, listConnections, exists, UPLOADS_DIR };

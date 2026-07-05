/**
 * Sync Activity Log — keeps last 100 sync events in memory
 * (persisted to sync-state/sync-log.json on each write)
 */
const fs = require('fs');
const path = require('path');
const LOG_FILE = path.join(__dirname,'..','sync-state','sync-log.json');
const MAX = 100;

function load() {
  try { return JSON.parse(fs.readFileSync(LOG_FILE,'utf8')); } catch { return []; }
}
function save(log) {
  fs.mkdirSync(path.dirname(LOG_FILE),{recursive:true});
  fs.writeFileSync(LOG_FILE, JSON.stringify(log,null,2));
}
function addEntry(type, direction, count, error=null) {
  const log = load();
  log.unshift({ id: Date.now(), type, direction, count, error, timestamp: new Date().toISOString() });
  if(log.length > MAX) log.length = MAX;
  save(log);
}
function getLog() { return load(); }
module.exports = { addEntry, getLog };

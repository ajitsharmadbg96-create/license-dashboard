require('dotenv').config();
const express = require('express');
const cors = require('cors');
const cron = require('node-cron');
const path = require('path');

const zoho = require('./services/zoho');
const microsoft = require('./services/microsoft');
const { syncZohoSentToMicrosoft, syncMicrosoftSentToZoho } = require('./services/sentItemsSync');
const { syncZohoCalendarToMs, syncMsCalendarToZoho } = require('./services/calendarSync');
const { buildMailboxMap, invalidateCache } = require('./services/directorySync');
const { addEntry, getLog } = require('./services/syncLog');
const auth = require('./auth');

auth.ensureDefaultAdmin();

const app = express();
app.use(cors());
app.use(express.json());

// Serve the dashboard UI from the same server/port as the API
app.use(express.static(path.join(__dirname, '..', 'frontend')));

const USE_MOCK = (process.env.USE_MOCK_DATA || 'true').toLowerCase() === 'true';

// In-memory cache of the latest combined snapshot + history
let latestSnapshot = { generatedAt: null, licenses: [] };
const history = []; // [{ timestamp, totalAvailable, totalConsumed }]
const MAX_HISTORY = 200;

async function refreshData() {
  let zohoData = [];
  let msData = [];

  try {
    zohoData = USE_MOCK ? zoho.getMockLicenseSummary() : await zoho.getLicenseSummary();
  } catch (err) {
    console.error('Zoho fetch failed:', err.message);
    zohoData = zoho.getMockLicenseSummary().map((d) => ({ ...d, error: 'Live fetch failed, showing fallback' }));
  }

  try {
    msData = USE_MOCK ? microsoft.getMockLicenseSummary() : await microsoft.getLicenseSummary();
  } catch (err) {
    console.error('Microsoft fetch failed:', err.message);
    msData = microsoft.getMockLicenseSummary().map((d) => ({ ...d, error: 'Live fetch failed, showing fallback' }));
  }

  const licenses = [...zohoData, ...msData];
  latestSnapshot = { generatedAt: new Date().toISOString(), licenses };

  const totalConsumed = licenses.reduce((sum, l) => sum + (l.consumed || 0), 0);
  const totalAvailable = licenses.reduce((sum, l) => sum + (l.available || 0), 0);

  history.push({ timestamp: latestSnapshot.generatedAt, totalConsumed, totalAvailable });
  if (history.length > MAX_HISTORY) history.shift();

  console.log(`[${latestSnapshot.generatedAt}] Refreshed license data (${licenses.length} plans)`);
}

// ---------- Auth routes (public) ----------

app.post('/api/login', (req, res) => {
  const { username, password } = req.body || {};
  const user = auth.findUser(username);
  if (!user || !auth.verifyPassword(user, password)) {
    return res.status(401).json({ error: 'Invalid username or password' });
  }
  const token = auth.issueToken(user);
  res.json({ token, username: user.username, role: user.role });
});

// ---------- Protected API routes ----------
// Viewer and Admin can both read; only Admin can refresh/sync/manage users.

app.get('/api/licenses', auth.requireAuth, (req, res) => {
  res.json(latestSnapshot);
});

app.get('/api/licenses/history', auth.requireAuth, (req, res) => {
  res.json(history);
});

app.post('/api/licenses/refresh', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  await refreshData();
  res.json(latestSnapshot);
});

app.get('/api/health', (req, res) => {
  res.json({ status: 'ok', mockMode: USE_MOCK });
});

// Manually trigger a Sent Items sync (Zoho -> Microsoft) — admin only
app.post('/api/sent-items-sync/run', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  try {
    const count = await syncZohoSentToMicrosoft();
    res.json({ status: 'ok', imported: count });
  } catch (err) {
    res.status(500).json({ status: 'error', message: err.message });
  }
});

// Manually trigger the reverse direction (Microsoft -> Zoho) — admin only
app.post('/api/sent-items-sync/run-reverse', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  try {
    const count = await syncMicrosoftSentToZoho();
    res.json({ status: 'ok', imported: count });
  } catch (err) {
    res.status(500).json({ status: 'error', message: err.message });
  }
});

// ---------- User provisioning (admin only) ----------
// Creates a mailbox in Zoho and/or Microsoft 365 in one call.
app.post('/api/provision-user', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  const { firstName, lastName, displayName, zohoEmail, msEmail, password, createIn } = req.body || {};
  if (!password || !createIn || (!createIn.zoho && !createIn.microsoft)) {
    return res.status(400).json({ error: 'password and createIn.{zoho|microsoft} are required' });
  }

  const results = {};

  if (createIn.zoho) {
    try {
      results.zoho = await zoho.createUser({
        emailAddress: zohoEmail, password, firstName, lastName, displayName,
      });
    } catch (err) {
      results.zoho = { error: err.response?.data || err.message };
    }
  }

  if (createIn.microsoft) {
    try {
      results.microsoft = await microsoft.createUser({
        userPrincipalName: msEmail, password,
        displayName: displayName || `${firstName} ${lastName}`,
      });
    } catch (err) {
      results.microsoft = { error: err.response?.data || err.message };
    }
  }

  // Bust the directory cache so the new user is picked up on the next sync run
  invalidateCache();

  res.json(results);
});

// Sync activity log
app.get('/api/sync-log', auth.requireAuth, (req, res) => {
  res.json(getLog());
});

// Calendar sync routes
app.post('/api/calendar-sync/run', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  try {
    const [zToM, mToZ] = await Promise.all([syncZohoCalendarToMs(), syncMsCalendarToZoho()]);
    addEntry('calendar','Zoho→Microsoft',zToM);
    addEntry('calendar','Microsoft→Zoho',mToZ);
    res.json({ status:'ok', zohoToMs:zToM, msToZoho:mToZ });
  } catch(err) {
    res.status(500).json({ status:'error', message:err.message });
  }
});

// Directory — list all matched user pairs (admin only)
app.get('/api/directory', auth.requireAuth, auth.requireRole('admin'), async (req, res) => {
  try {
    const map = await buildMailboxMap(req.query.refresh === 'true');
    res.json({ count: map.length, users: map });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Sync status endpoint
app.get('/api/sync-status', auth.requireAuth, (req, res) => {
  res.json({
    sentItems: { schedule: 'every 5 minutes', directions: 'Zoho ↔ Microsoft' },
    calendar:  { schedule: 'every 10 minutes', directions: 'Zoho ↔ Microsoft' },
  });
});

app.get('/api/users', auth.requireAuth, auth.requireRole('admin'), (req, res) => {
  const users = auth.loadUsers().map((u) => ({ username: u.username, role: u.role }));
  res.json(users);
});

app.post('/api/users', auth.requireAuth, auth.requireRole('admin'), (req, res) => {
  const { username, password, role } = req.body || {};
  if (!username || !password || !['admin', 'viewer'].includes(role)) {
    return res.status(400).json({ error: 'username, password, and role (admin|viewer) are required' });
  }
  try {
    auth.addUser(username, password, role);
    res.json({ status: 'ok' });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

app.delete('/api/users/:username', auth.requireAuth, auth.requireRole('admin'), (req, res) => {
  auth.removeUser(req.params.username);
  res.json({ status: 'ok' });
});

const PORT = process.env.PORT || 4000;

refreshData().then(() => {
  app.listen(PORT, () => {
    console.log(`License dashboard API running on http://localhost:${PORT}`);
    console.log(`Mock mode: ${USE_MOCK}`);
  });
});

// Refresh license data every hour
cron.schedule('0 * * * *', refreshData);

// Check for newly sent Zoho mail every 5 minutes and mirror into
// Microsoft Sent Items. Adjust frequency to taste.
cron.schedule('*/5 * * * *', () => {
  syncZohoSentToMicrosoft().catch((err) =>
    console.error('Scheduled Sent Items sync (Zoho->MS) failed:', err.message)
  );
});

// Same in reverse: Microsoft -> Zoho, offset by a couple minutes so
// the two jobs don't hit the same APIs at the exact same second.
cron.schedule('2-59/5 * * * *', () => {
  syncMicrosoftSentToZoho().catch((err) =>
    console.error('Scheduled Sent Items sync (MS->Zoho) failed:', err.message)
  );
});

cron.schedule('*/5 * * * *', async () => {
  try { const n=await syncZohoSentToMicrosoft(); addEntry('sent','Zoho→Microsoft',n); }
  catch(err){ addEntry('sent','Zoho→Microsoft',0,err.message); console.error('Sent sync (Z→M) failed:',err.message); }
});
cron.schedule('2-59/5 * * * *', async () => {
  try { const n=await syncMicrosoftSentToZoho(); addEntry('sent','Microsoft→Zoho',n); }
  catch(err){ addEntry('sent','Microsoft→Zoho',0,err.message); console.error('Sent sync (M→Z) failed:',err.message); }
});
cron.schedule('*/10 * * * *', async () => {
  try { const n=await syncZohoCalendarToMs(); addEntry('calendar','Zoho→Microsoft',n); }
  catch(err){ addEntry('calendar','Zoho→Microsoft',0,err.message); console.error('Cal sync (Z→M) failed:',err.message); }
});
cron.schedule('5-59/10 * * * *', async () => {
  try { const n=await syncMsCalendarToZoho(); addEntry('calendar','Microsoft→Zoho',n); }
  catch(err){ addEntry('calendar','Microsoft→Zoho',0,err.message); console.error('Cal sync (M→Z) failed:',err.message); }
});

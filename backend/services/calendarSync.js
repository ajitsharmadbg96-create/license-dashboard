/**
 * Calendar Sync — Zoho Calendar ↔ Microsoft 365 (bidirectional)
 * ---------------------------------------------------------------
 * Runs on a schedule (every 10 minutes by default).
 *
 * Zoho → Microsoft:
 *   Reads new/updated events from each Zoho user's default calendar,
 *   creates/updates matching events in the corresponding Microsoft mailbox.
 *
 * Microsoft → Zoho:
 *   Reads new/updated events from each Microsoft mailbox calendar,
 *   creates/updates matching events in the corresponding Zoho calendar.
 *
 * Loop prevention:
 *   Every synced event is tagged with an extended property / description
 *   marker (X-CalSync-Source). When reading source calendars, events
 *   already carrying that marker are skipped so they never bounce back.
 *
 * State:
 *   backend/sync-state/calendar-sync-state.json
 *   Tracks lastSyncTime per mailbox so only changed events are fetched
 *   on each run.
 */

const axios = require('axios');
const fs = require('fs');
const path = require('path');
const { buildMailboxMap } = require('./directorySync');

const STATE_FILE = path.join(__dirname, '..', 'sync-state', 'calendar-sync-state.json');
const SYNC_MARKER = 'X-CalSync-Source:SGSPL-CLOUD-SYNC';

// ---------- state helpers ----------

function loadState() {
  try { return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8')); }
  catch { return {}; }
}

function saveState(state) {
  fs.mkdirSync(path.dirname(STATE_FILE), { recursive: true });
  fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2));
}

// ---------- Zoho auth ----------

let zohoToken = null;
let zohoTokenExpiry = 0;

async function getZohoToken() {
  if (zohoToken && Date.now() < zohoTokenExpiry) return zohoToken;
  const { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_REFRESH_TOKEN, ZOHO_ACCOUNTS_DOMAIN } = process.env;
  const params = new URLSearchParams({
    refresh_token: ZOHO_REFRESH_TOKEN,
    client_id: ZOHO_CLIENT_ID,
    client_secret: ZOHO_CLIENT_SECRET,
    grant_type: 'refresh_token',
  });
  const res = await axios.post(`${ZOHO_ACCOUNTS_DOMAIN}/oauth/v2/token`, params);
  zohoToken = res.data.access_token;
  zohoTokenExpiry = Date.now() + (res.data.expires_in - 60) * 1000;
  return zohoToken;
}

// ---------- Microsoft auth ----------

let msToken = null;
let msTokenExpiry = 0;

async function getMsToken() {
  if (msToken && Date.now() < msTokenExpiry) return msToken;
  const { MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET } = process.env;
  const params = new URLSearchParams({
    client_id: MS_CLIENT_ID,
    client_secret: MS_CLIENT_SECRET,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });
  const res = await axios.post(
    `https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/token`,
    params
  );
  msToken = res.data.access_token;
  msTokenExpiry = Date.now() + (res.data.expires_in - 60) * 1000;
  return msToken;
}

// ---------- Zoho Calendar helpers ----------

async function getZohoDefaultCalendarId(accountId) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const res = await axios.get(
    `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/calendars`,
    { headers: { Authorization: `Zoho-oauthtoken ${token}` } }
  );
  const calendars = res.data?.data || [];
  // The default calendar usually has isPrimary true or type 'own'
  const primary = calendars.find((c) => c.isPrimary || c.type === 'own') || calendars[0];
  if (!primary) throw new Error(`No calendar found for Zoho account ${accountId}`);
  return primary.calendarId || primary.uid;
}

async function listNewZohoEvents(accountId, calendarId, sinceISO) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const res = await axios.get(
    `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/calendars/${calendarId}/events`,
    {
      headers: { Authorization: `Zoho-oauthtoken ${token}` },
      params: {
        range_type: 'updatedtime',
        range_start: sinceISO,
        range_end: new Date(Date.now() + 365 * 24 * 3600 * 1000).toISOString(),
        limit: 100,
      },
    }
  );
  return (res.data?.data?.events || []).filter(
    (e) => !e.description?.includes(SYNC_MARKER) && !e.notes?.includes(SYNC_MARKER)
  );
}

function zohoEventToMs(e) {
  const notes = (e.description || e.notes || '') + `\n\n${SYNC_MARKER}`;
  return {
    subject: e.title || e.summary || '(No title)',
    body: { contentType: 'text', content: notes },
    start: {
      dateTime: e.dateandtime?.start || e.start?.dateTime || e.start,
      timeZone: e.dateandtime?.timezone || 'UTC',
    },
    end: {
      dateTime: e.dateandtime?.end || e.end?.dateTime || e.end,
      timeZone: e.dateandtime?.timezone || 'UTC',
    },
    location: { displayName: e.location || '' },
    isAllDay: !!e.isallday,
    singleValueExtendedProperties: [
      { id: 'String {66f5a359-4659-4830-9070-00047ec6ac6e} Name ZohoEventId', value: String(e.uid || e.calEventId || '') },
    ],
  };
}

async function createZohoEvent(accountId, calendarId, msEvent) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;

  const notes = (msEvent.body?.content || '') + `\n\n${SYNC_MARKER}`;
  const payload = {
    dateandtime: {
      start: msEvent.start?.dateTime || msEvent.start?.date,
      end: msEvent.end?.dateTime || msEvent.end?.date,
      timezone: msEvent.start?.timeZone || 'UTC',
    },
    title: msEvent.subject || '(No title)',
    description: notes,
    location: msEvent.location?.displayName || '',
    isallday: msEvent.isAllDay || false,
  };

  const res = await axios.post(
    `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/calendars/${calendarId}/events`,
    payload,
    { headers: { Authorization: `Zoho-oauthtoken ${token}` } }
  );
  return res.data;
}

// ---------- Microsoft Calendar helpers ----------

async function listNewMsEvents(userPrincipalName, sinceISO) {
  const token = await getMsToken();
  const sinceUrl = encodeURIComponent(sinceISO);
  const futureUrl = encodeURIComponent(new Date(Date.now() + 365 * 24 * 3600 * 1000).toISOString());
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userPrincipalName)}/calendarView?startDateTime=${sinceUrl}&endDateTime=${futureUrl}&$top=100&$orderby=lastModifiedDateTime`;

  const res = await axios.get(url, {
    headers: { Authorization: `Bearer ${token}`, Prefer: 'outlook.timezone="UTC"' },
  });

  return (res.data.value || []).filter(
    (e) => !e.body?.content?.includes(SYNC_MARKER) && !e.bodyPreview?.includes(SYNC_MARKER)
  );
}

async function createMsEvent(userPrincipalName, eventPayload) {
  const token = await getMsToken();
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userPrincipalName)}/events`;
  const res = await axios.post(url, eventPayload, {
    headers: { Authorization: `Bearer ${token}` },
  });
  return res.data;
}

// ---------- Zoho → Microsoft ----------

async function syncZohoCalendarToMs() {
  const MAILBOX_MAP = await buildMailboxMap();
  const state = loadState();
  let total = 0;

  for (const mapping of MAILBOX_MAP) {
    const { zohoAccountId, msUserPrincipalName } = mapping;
    const key = `zcal:${zohoAccountId}`;
    const sinceISO = state[key] || new Date(Date.now() - 24 * 3600 * 1000).toISOString();

    try {
      const calId = await getZohoDefaultCalendarId(zohoAccountId);
      const events = await listNewZohoEvents(zohoAccountId, calId, sinceISO);

      for (const evt of events) {
        try {
          const msPayload = zohoEventToMs(evt);
          await createMsEvent(msUserPrincipalName, msPayload);
          total++;
        } catch (err) {
          console.error(`[cal-sync] Zoho→MS: failed event "${evt.title}":`, err.response?.data || err.message);
        }
      }

      state[key] = new Date().toISOString();
    } catch (err) {
      console.error(`[cal-sync] Zoho→MS: failed for account ${zohoAccountId}:`, err.response?.data || err.message);
    }
  }

  saveState(state);
  if (total > 0) console.log(`[cal-sync] Zoho→MS: synced ${total} event(s)`);
  return total;
}

// ---------- Microsoft → Zoho ----------

async function syncMsCalendarToZoho() {
  const MAILBOX_MAP = await buildMailboxMap();
  const state = loadState();
  let total = 0;

  for (const mapping of MAILBOX_MAP) {
    const { zohoAccountId, msUserPrincipalName } = mapping;
    const key = `mscal:${msUserPrincipalName}`;
    const sinceISO = state[key] || new Date(Date.now() - 24 * 3600 * 1000).toISOString();

    try {
      const calId = await getZohoDefaultCalendarId(zohoAccountId);
      const events = await listNewMsEvents(msUserPrincipalName, sinceISO);

      for (const evt of events) {
        try {
          await createZohoEvent(zohoAccountId, calId, evt);
          total++;
        } catch (err) {
          console.error(`[cal-sync] MS→Zoho: failed event "${evt.subject}":`, err.response?.data || err.message);
        }
      }

      state[key] = new Date().toISOString();
    } catch (err) {
      console.error(`[cal-sync] MS→Zoho: failed for ${msUserPrincipalName}:`, err.response?.data || err.message);
    }
  }

  saveState(state);
  if (total > 0) console.log(`[cal-sync] MS→Zoho: synced ${total} event(s)`);
  return total;
}

module.exports = { syncZohoCalendarToMs, syncMsCalendarToZoho };

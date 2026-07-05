/**
 * Sent Items Sync
 * ----------------
 * Problem: when a user sends mail from Zoho, only Zoho's "Sent" folder
 * records it. Microsoft never sees that send event, so the mailbox on
 * the Microsoft side has no copy in Sent Items.
 *
 * Fix: poll Zoho's Sent folder on a schedule, find messages sent since
 * the last run, fetch their raw MIME, and import each one into the
 * matching Microsoft mailbox's Sent Items folder via Graph.
 *
 * This is one-directional (Zoho -> Microsoft) by default, matching your
 * scenario. To mirror the other direction too, call
 * syncMicrosoftSentToZoho() the same way on its own schedule.
 */

const axios = require('axios');
const fs = require('fs');
const path = require('path');
const { buildMailboxMap } = require('./directorySync');

const STATE_FILE = path.join(__dirname, '..', 'sync-state', 'sent-items-sync-state.json');

// ---------- shared state (per-user last-synced timestamp) ----------

function loadState() {
  try {
    return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8'));
  } catch {
    return {};
  }
}

function saveState(state) {
  fs.mkdirSync(path.dirname(STATE_FILE), { recursive: true });
  fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2));
}

// ---------- Zoho: read Sent folder ----------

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

// Find the Sent folder's ID for a given Zoho mail account.
async function getZohoSentFolderId(accountId) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const res = await axios.get(`${ZOHO_API_DOMAIN}/api/accounts/${accountId}/folders`, {
    headers: { Authorization: `Zoho-oauthtoken ${token}` },
  });
  const folders = res.data?.data || [];
  const sent = folders.find((f) => /sent/i.test(f.folderName));
  if (!sent) throw new Error(`No Sent folder found for Zoho account ${accountId}`);
  return sent.folderId;
}

// List messages in Sent folder newer than `sinceMs` (epoch ms).
async function listNewZohoSentMessages(accountId, folderId, sinceMs) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const res = await axios.get(
    `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/messages/view`,
    {
      headers: { Authorization: `Zoho-oauthtoken ${token}` },
      params: { folderId, sortBy: 'date', sortorder: false, limit: 50 },
    }
  );
  const messages = res.data?.data || [];
  return messages.filter((m) => Number(m.sentDateInGMT || m.receivedTime) > sinceMs);
}

// Fetch the raw RFC 822 MIME content of one Zoho message.
async function getZohoRawMessage(accountId, folderId, messageId) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const res = await axios.get(
    `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/folders/${folderId}/messages/${messageId}/content`,
    {
      headers: { Authorization: `Zoho-oauthtoken ${token}` },
      responseType: 'text',
    }
  );
  return res.data; // raw MIME text
}

// ---------- loop-prevention ----------
// Without this, a message synced Zoho->MS could later be picked up by
// the MS->Zoho pass as "new" and bounce back and forth forever.
// We tag every imported copy with a marker header and skip anything
// that already carries it when reading source folders.
const SYNC_MARKER_HEADER = 'X-License-Dashboard-Synced';

function hasMarker(rawMime) {
  return rawMime.includes(`${SYNC_MARKER_HEADER}:`);
}

function withMarker(rawMime) {
  // Insert the header right after the first line break (top of headers).
  const idx = rawMime.indexOf('\r\n');
  const splitAt = idx !== -1 ? idx : rawMime.indexOf('\n');
  if (splitAt === -1) return `${SYNC_MARKER_HEADER}: true\r\n${rawMime}`;
  return `${rawMime.slice(0, splitAt)}\r\n${SYNC_MARKER_HEADER}: true${rawMime.slice(splitAt)}`;
}

// ---------- Microsoft: write into Sent Items ----------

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

/**
 * Import a raw MIME message directly into a user's Sent Items folder.
 * userPrincipalName: e.g. "jane@yourcompany.com" (the Microsoft mailbox
 * that should end up showing this message as sent).
 */
async function importIntoMicrosoftSentItems(userPrincipalName, rawMime) {
  const token = await getMsToken();
  // Graph creates the message in the target folder from raw MIME.
  // Sending isDraft:false is implied by importing into Sent Items;
  // Graph will mark it as a sent, non-draft message in that folder.
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(
    userPrincipalName
  )}/mailFolders/SentItems/messages`;

  await axios.post(url, withMarker(rawMime), {
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'text/plain',
    },
  });
}

// ---------- main sync routine ----------

async function syncZohoSentToMicrosoft() {
  const MAILBOX_MAP = await buildMailboxMap();
  const state = loadState();
  let importedTotal = 0;

  for (const mapping of MAILBOX_MAP) {
    const { zohoAccountId, msUserPrincipalName } = mapping;
    const key = `zoho:${zohoAccountId}`;
    const sinceMs = state[key] || 0;

    try {
      const folderId = await getZohoSentFolderId(zohoAccountId);
      const newMessages = await listNewZohoSentMessages(zohoAccountId, folderId, sinceMs);

      if (newMessages.length === 0) continue;

      let maxTimestamp = sinceMs;
      for (const msg of newMessages) {
        const ts = Number(msg.sentDateInGMT || msg.receivedTime);
        try {
          const rawMime = await getZohoRawMessage(zohoAccountId, folderId, msg.messageId);
          if (hasMarker(rawMime)) {
            if (ts > maxTimestamp) maxTimestamp = ts;
            continue; // already synced from the other side, don't bounce it back
          }
          await importIntoMicrosoftSentItems(msUserPrincipalName, rawMime);
          importedTotal += 1;
        } catch (err) {
          console.error(
            `Failed to import message ${msg.messageId} for ${msUserPrincipalName}:`,
            err.response?.data || err.message
          );
          continue; // skip this message, keep going; don't advance timestamp past it
        }
        if (ts > maxTimestamp) maxTimestamp = ts;
      }

      state[key] = maxTimestamp;
    } catch (err) {
      console.error(`Sync failed for Zoho account ${zohoAccountId}:`, err.response?.data || err.message);
    }
  }

  saveState(state);
  if (importedTotal > 0) {
    console.log(`[sent-items-sync] Imported ${importedTotal} message(s) into Microsoft Sent Items.`);
  }
  return importedTotal;
}

// Read a user's Sent Items messages newer than sinceMs, via Graph.
async function listNewMsSentMessages(userPrincipalName, sinceMs) {
  const token = await getMsToken();
  const sinceIso = new Date(sinceMs).toISOString();
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(
    userPrincipalName
  )}/mailFolders/SentItems/messages?$filter=sentDateTime ge ${sinceIso}&$orderby=sentDateTime asc&$top=50`;

  const res = await axios.get(url, { headers: { Authorization: `Bearer ${token}` } });
  return res.data.value || [];
}

// Fetch the raw MIME ($value) of a specific Microsoft message.
async function getMsRawMessage(userPrincipalName, messageId) {
  const token = await getMsToken();
  const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(
    userPrincipalName
  )}/messages/${messageId}/$value`;

  const res = await axios.get(url, {
    headers: { Authorization: `Bearer ${token}` },
    responseType: 'text',
  });
  return res.data;
}

// Import a raw MIME message into a Zoho account's Sent folder.
// Zoho Mail API: POST /api/accounts/{accountId}/messages/import
// with Content-Type: message/rfc822 and a folderId query param
// pointing at the Sent folder. Confirm this exact path against
// https://www.zoho.com/mail/help/api/ for your account type — some
// Zoho plans expose this as /folders/{folderId}/messages/import.
async function importIntoZohoSent(accountId, folderId, rawMime) {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN } = process.env;
  const url = `${ZOHO_API_DOMAIN}/api/accounts/${accountId}/messages/import`;

  await axios.post(url, withMarker(rawMime), {
    headers: {
      Authorization: `Zoho-oauthtoken ${token}`,
      'Content-Type': 'message/rfc822',
    },
    params: { folderId },
  });
}

async function syncMicrosoftSentToZoho() {
  const MAILBOX_MAP = await buildMailboxMap();
  const state = loadState();
  let importedTotal = 0;

  for (const mapping of MAILBOX_MAP) {
    const { zohoAccountId, msUserPrincipalName } = mapping;
    const key = `ms:${msUserPrincipalName}`;
    const sinceMs = state[key] || 0;

    try {
      const newMessages = await listNewMsSentMessages(msUserPrincipalName, sinceMs);
      if (newMessages.length === 0) continue;

      const zohoFolderId = await getZohoSentFolderId(zohoAccountId);
      let maxTimestamp = sinceMs;

      for (const msg of newMessages) {
        const ts = new Date(msg.sentDateTime).getTime();
        try {
          const rawMime = await getMsRawMessage(msUserPrincipalName, msg.id);
          if (hasMarker(rawMime)) {
            if (ts > maxTimestamp) maxTimestamp = ts;
            continue;
          }
          await importIntoZohoSent(zohoAccountId, zohoFolderId, rawMime);
          importedTotal += 1;
        } catch (err) {
          console.error(
            `Failed to import MS message ${msg.id} into Zoho account ${zohoAccountId}:`,
            err.response?.data || err.message
          );
          continue;
        }
        if (ts > maxTimestamp) maxTimestamp = ts;
      }

      state[key] = maxTimestamp;
    } catch (err) {
      console.error(`Reverse sync failed for ${msUserPrincipalName}:`, err.response?.data || err.message);
    }
  }

  saveState(state);
  if (importedTotal > 0) {
    console.log(`[sent-items-sync] Imported ${importedTotal} message(s) into Zoho Sent.`);
  }
  return importedTotal;
}

module.exports = { syncZohoSentToMicrosoft, syncMicrosoftSentToZoho };

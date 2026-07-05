/**
 * Directory Discovery
 * -------------------
 * Automatically fetches all active users from both Zoho Mail and
 * Microsoft 365 and builds a unified mailbox map by matching on
 * email address. No manual MAILBOX_MAP needed anywhere.
 *
 * Called by sentItemsSync and calendarSync at the start of each
 * sync run. Result is cached for 30 minutes so the directories
 * aren't hammered on every cron tick.
 *
 * Matching logic:
 *   1. Pull all Zoho accounts → index by primaryEmailAddress (lowercase)
 *   2. Pull all Microsoft users with mailboxes → index by
 *      userPrincipalName and all proxyAddresses (lowercase)
 *   3. For each Zoho user, find a Microsoft user whose UPN or any
 *      proxy address matches the Zoho primary address
 *   4. Return matched pairs as { zohoAccountId, msUserPrincipalName }
 *
 * If a user exists in one system but not the other (not yet provisioned
 * on both sides) they are simply skipped — no error, just logged once.
 */

const axios = require('axios');

let cachedMap = null;
let cacheExpiry = 0;
const CACHE_TTL_MS = 30 * 60 * 1000; // 30 minutes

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

// ---------- Fetch all Zoho accounts ----------

async function fetchAllZohoUsers() {
  const token = await getZohoToken();
  const { ZOHO_API_DOMAIN, ZOHO_ORG_ID } = process.env;
  const headers = { Authorization: `Zoho-oauthtoken ${token}` };

  let allUsers = [];
  let start = 0;
  const limit = 200;

  while (true) {
    const res = await axios.get(
      `${ZOHO_API_DOMAIN}/api/organization/${ZOHO_ORG_ID}/accounts`,
      { headers, params: { start, limit } }
    );

    const users = res.data?.data || [];
    allUsers = allUsers.concat(users);

    // Zoho paginates — stop when we get fewer than limit
    if (users.length < limit) break;
    start += limit;
  }

  console.log(`[directory] Found ${allUsers.length} Zoho user(s)`);
  return allUsers;
}

// ---------- Fetch all Microsoft users with mailboxes ----------

async function fetchAllMsUsers() {
  const token = await getMsToken();
  const headers = { Authorization: `Bearer ${token}` };

  let allUsers = [];
  // Only fetch users that have a mailbox (assignedLicenses not empty,
  // or more reliably: filter by mail ne null)
  let url = `https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,mail,proxyAddresses,accountEnabled&$filter=accountEnabled eq true&$top=999`;

  while (url) {
    const res = await axios.get(url, { headers });
    allUsers = allUsers.concat(res.data.value || []);
    url = res.data['@odata.nextLink'] || null;
  }

  // Filter to only users with a mail attribute (has a mailbox)
  const withMailbox = allUsers.filter((u) => u.mail || u.userPrincipalName);
  console.log(`[directory] Found ${withMailbox.length} Microsoft user(s) with mailboxes`);
  return withMailbox;
}

// ---------- Build the unified map ----------

async function buildMailboxMap(force = false) {
  if (!force && cachedMap && Date.now() < cacheExpiry) {
    return cachedMap;
  }

  let zohoUsers = [];
  let msUsers = [];

  try {
    zohoUsers = await fetchAllZohoUsers();
  } catch (err) {
    console.error('[directory] Failed to fetch Zoho users:', err.response?.data || err.message);
  }

  try {
    msUsers = await fetchAllMsUsers();
  } catch (err) {
    console.error('[directory] Failed to fetch Microsoft users:', err.response?.data || err.message);
  }

  // Build MS lookup: email → user object
  const msLookup = new Map();
  for (const u of msUsers) {
    const upn = (u.userPrincipalName || '').toLowerCase();
    const mail = (u.mail || '').toLowerCase();
    if (upn) msLookup.set(upn, u);
    if (mail && mail !== upn) msLookup.set(mail, u);
    // Also index all proxy addresses (aliases)
    for (const proxy of u.proxyAddresses || []) {
      const addr = proxy.replace(/^smtp:/i, '').toLowerCase();
      if (addr) msLookup.set(addr, u);
    }
  }

  const map = [];
  const skipped = [];

  for (const zu of zohoUsers) {
    const primaryEmail = (
      zu.primaryEmailAddress ||
      zu.emailAddress ||
      zu.mailId ||
      ''
    ).toLowerCase();

    if (!primaryEmail) continue;

    const msUser = msLookup.get(primaryEmail);
    if (msUser) {
      map.push({
        zohoAccountId: String(zu.accountId || zu.aid || zu.id),
        zohoEmail: primaryEmail,
        msUserPrincipalName: msUser.userPrincipalName,
        displayName: msUser.displayName || zu.displayName || primaryEmail,
      });
    } else {
      skipped.push(primaryEmail);
    }
  }

  if (skipped.length > 0) {
    console.log(`[directory] ${skipped.length} Zoho user(s) not matched in Microsoft (not provisioned on both sides): ${skipped.join(', ')}`);
  }

  console.log(`[directory] Matched ${map.length} user pair(s) for sync`);

  cachedMap = map;
  cacheExpiry = Date.now() + CACHE_TTL_MS;
  return map;
}

// Force a cache refresh (called when a new user is provisioned via the dashboard)
function invalidateCache() {
  cachedMap = null;
  cacheExpiry = 0;
}

module.exports = { buildMailboxMap, invalidateCache };

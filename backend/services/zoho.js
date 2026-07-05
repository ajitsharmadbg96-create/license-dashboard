const axios = require('axios');

let cachedToken = null;
let tokenExpiry = 0;

async function getAccessToken() {
  if (cachedToken && Date.now() < tokenExpiry) return cachedToken;

  const { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_REFRESH_TOKEN, ZOHO_ACCOUNTS_DOMAIN } = process.env;
  const url = `${ZOHO_ACCOUNTS_DOMAIN}/oauth/v2/token`;

  const params = new URLSearchParams();
  params.append('refresh_token', ZOHO_REFRESH_TOKEN);
  params.append('client_id', ZOHO_CLIENT_ID);
  params.append('client_secret', ZOHO_CLIENT_SECRET);
  params.append('grant_type', 'refresh_token');

  const res = await axios.post(url, params);
  cachedToken = res.data.access_token;
  tokenExpiry = Date.now() + (res.data.expires_in - 60) * 1000;
  return cachedToken;
}

// Zoho Mail: organization-level account/license info.
// Endpoint: GET {api_domain}/api/organization/{zoid}
// Response includes licenseCount (seats purchased) and usersCount
// (seats currently in use) directly — confirmed against a real
// response, no need to also call the /accounts endpoint just to count.
async function getLicenseSummary() {
  const token = await getAccessToken();
  const { ZOHO_API_DOMAIN, ZOHO_ORG_ID } = process.env;

  const headers = { Authorization: `Zoho-oauthtoken ${token}` };

  const orgRes = await axios.get(
    `${ZOHO_API_DOMAIN}/api/organization/${ZOHO_ORG_ID}`,
    { headers }
  );

  const data = orgRes.data?.data || {};
  const total = data.licenseCount ?? 0;
  const consumed = data.usersCount ?? 0;

  return [
    {
      provider: 'Zoho',
      planId: 'zoho-mail',
      planName: data.basePlan || data.planType || 'Zoho Mail',
      total,
      consumed,
      available: total - consumed,
    },
  ];
}

function getMockLicenseSummary() {
  return [
    { provider: 'Zoho', planId: 'zoho-mail-premium', planName: 'Zoho Mail Premium', total: 50, consumed: 42, available: 8 },
  ];
}

// Create a new mailbox/user account in the Zoho organization.
// Zoho Mail API: POST /api/organization/{zoid}/accounts
// Required fields per Zoho's docs: primaryEmailAddress, password,
// displayName, firstName, lastName, role (optional). Adjust field
// names if your Zoho plan's API version differs slightly — check
// https://www.zoho.com/mail/help/api/ for your account's exact schema.
async function createUser({ emailAddress, password, firstName, lastName, displayName }) {
  const token = await getAccessToken();
  const { ZOHO_API_DOMAIN, ZOHO_ORG_ID } = process.env;

  const res = await axios.post(
    `${ZOHO_API_DOMAIN}/api/organization/${ZOHO_ORG_ID}/accounts`,
    {
      primaryEmailAddress: emailAddress,
      password,
      firstName,
      lastName,
      displayName: displayName || `${firstName} ${lastName}`,
    },
    { headers: { Authorization: `Zoho-oauthtoken ${token}` } }
  );

  return res.data;
}

module.exports = { getLicenseSummary, getMockLicenseSummary, createUser };

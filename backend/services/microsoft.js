const axios = require('axios');

let cachedToken = null;
let tokenExpiry = 0;

async function getAccessToken() {
  if (cachedToken && Date.now() < tokenExpiry) return cachedToken;

  const { MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET } = process.env;
  const url = `https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/token`;

  const params = new URLSearchParams();
  params.append('client_id', MS_CLIENT_ID);
  params.append('client_secret', MS_CLIENT_SECRET);
  params.append('scope', 'https://graph.microsoft.com/.default');
  params.append('grant_type', 'client_credentials');

  const res = await axios.post(url, params);
  cachedToken = res.data.access_token;
  tokenExpiry = Date.now() + (res.data.expires_in - 60) * 1000;
  return cachedToken;
}

// Friendly names for common SKU part numbers. Extend as needed.
const SKU_NAME_MAP = {
  ENTERPRISEPACK: 'Office 365 E3',
  ENTERPRISEPREMIUM: 'Office 365 E5',
  SPE_E3: 'Microsoft 365 E3',
  SPE_E5: 'Microsoft 365 E5',
  O365_BUSINESS_ESSENTIALS: 'Microsoft 365 Business Basic',
  O365_BUSINESS_PREMIUM: 'Microsoft 365 Business Standard',
  SPB: 'Microsoft 365 Business Premium',
  EXCHANGESTANDARD: 'Exchange Online Plan 1',
  EXCHANGEENTERPRISE: 'Exchange Online Plan 2',
};

async function getLicenseSummary() {
  const token = await getAccessToken();
  const res = await axios.get('https://graph.microsoft.com/v1.0/subscribedSkus', {
    headers: { Authorization: `Bearer ${token}` },
  });

  return res.data.value.map((sku) => ({
    provider: 'Microsoft',
    planId: sku.skuId,
    planName: SKU_NAME_MAP[sku.skuPartNumber] || sku.skuPartNumber,
    total: sku.prepaidUnits.enabled,
    consumed: sku.consumedUnits,
    available: sku.prepaidUnits.enabled - sku.consumedUnits,
  }));
}

function getMockLicenseSummary() {
  return [
    { provider: 'Microsoft', planId: 'mock-e3', planName: 'Microsoft 365 E3', total: 100, consumed: 87, available: 13 },
    { provider: 'Microsoft', planId: 'mock-e5', planName: 'Microsoft 365 E5', total: 20, consumed: 18, available: 2 },
    { provider: 'Microsoft', planId: 'mock-basic', planName: 'Microsoft 365 Business Basic', total: 50, consumed: 31, available: 19 },
  ];
}

// Create a new user/mailbox in Microsoft 365 via Graph.
// Requires the app's existing Mail.ReadWrite permission plus
// User.ReadWrite.All (application) granted with admin consent.
async function createUser({ userPrincipalName, password, displayName, mailNickname, usageLocation }) {
  const token = await getAccessToken();

  const res = await axios.post(
    'https://graph.microsoft.com/v1.0/users',
    {
      accountEnabled: true,
      displayName,
      mailNickname: mailNickname || userPrincipalName.split('@')[0],
      userPrincipalName,
      usageLocation: usageLocation || 'IN',
      passwordProfile: {
        forceChangePasswordNextSignIn: true,
        password,
      },
    },
    { headers: { Authorization: `Bearer ${token}` } }
  );

  return res.data;
}

module.exports = { getLicenseSummary, getMockLicenseSummary, createUser };

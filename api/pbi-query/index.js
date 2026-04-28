const axios = require('axios');
const qs    = require('qs');

const TENANT_ID     = process.env.AAD_TENANT_ID;
const CLIENT_ID     = process.env.AAD_CLIENT_ID;
const CLIENT_SECRET = process.env.AAD_CLIENT_SECRET;
const DATASET_ID    = '4da96e14-b43c-470d-b4d9-4b8dff4b0ad2';
const PBI_SCOPE     = 'https://analysis.windows.net/powerbi/api/.default';

// Exchange the user's SWA-issued access token for a Power BI scoped token via OBO.
// Requires the AAD app to have delegated Dataset.Read.All permission for Power BI.
async function getPbiToken(userToken) {
  const url  = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`;
  const body = qs.stringify({
    grant_type:           'urn:ietf:params:oauth:grant-type:jwt-bearer',
    client_id:             CLIENT_ID,
    client_secret:         CLIENT_SECRET,
    assertion:             userToken,
    scope:                 PBI_SCOPE,
    requested_token_use:  'on_behalf_of',
  });
  const { data } = await axios.post(url, body);
  return data.access_token;
}

module.exports = async function (context, req) {
  try {
    const { daxQuery } = req.body || {};
    if (!daxQuery) {
      context.res = { status: 400, body: { error: 'daxQuery is required' } };
      return;
    }

    // Azure Static Web Apps forwards the user's AAD access token automatically
    // when built-in authentication is enabled.
    const userToken = req.headers['x-ms-token-aad-access-token'];
    if (!userToken) {
      context.res = { status: 401, body: { error: 'Unauthorized' } };
      return;
    }

    const token = await getPbiToken(userToken);
    const url   = `https://api.powerbi.com/v1.0/myorg/datasets/${DATASET_ID}/executeQueries`;
    const { data } = await axios.post(
      url,
      { queries: [{ query: daxQuery }], serializerSettings: { includeNulls: true } },
      { headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' } }
    );
    context.res = {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: data.results[0].tables[0].rows
    };
  } catch (err) {
    context.log.error(err.message);
    const status = err.response?.status === 401 ? 401 : 500;
    context.res  = { status, body: { error: err.message } };
  }
};

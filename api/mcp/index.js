/**
 * Power BI MCP Server — Azure Function
 *
 * Implements the Model Context Protocol (MCP) over HTTP/JSON-RPC 2.0.
 * Each request must carry the user's AAD access token, which is exchanged
 * for a Power BI token via the On-Behalf-Of (OBO) grant so queries execute
 * under the authenticated user's own PBI permissions.
 *
 * Transport: HTTP POST  →  JSON-RPC 2.0 response
 * Session header (optional): Mcp-Session-Id
 */
const axios = require('axios');
const qs    = require('qs');

const TENANT_ID     = process.env.AAD_TENANT_ID;
const CLIENT_ID     = process.env.AAD_CLIENT_ID;
const CLIENT_SECRET = process.env.AAD_CLIENT_SECRET;
const DATASET_ID    = '4da96e14-b43c-470d-b4d9-4b8dff4b0ad2';
const PBI_SCOPE     = 'https://analysis.windows.net/powerbi/api/.default';

// ── Auth ──────────────────────────────────────────────────────────────────────

async function getPbiToken(userToken) {
  const url  = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`;
  const body = qs.stringify({
    grant_type:          'urn:ietf:params:oauth:grant-type:jwt-bearer',
    client_id:            CLIENT_ID,
    client_secret:        CLIENT_SECRET,
    assertion:            userToken,
    scope:                PBI_SCOPE,
    requested_token_use: 'on_behalf_of',
  });
  const { data } = await axios.post(url, body);
  return data.access_token;
}

// ── PBI helpers ───────────────────────────────────────────────────────────────

async function executeDaxQuery(pbiToken, daxQuery) {
  const url = `https://api.powerbi.com/v1.0/myorg/datasets/${DATASET_ID}/executeQueries`;
  const { data } = await axios.post(
    url,
    { queries: [{ query: daxQuery }], serializerSettings: { includeNulls: true } },
    { headers: { Authorization: `Bearer ${pbiToken}`, 'Content-Type': 'application/json' } }
  );
  return data.results[0].tables[0].rows;
}

async function listDatasets(pbiToken) {
  const { data } = await axios.get(
    'https://api.powerbi.com/v1.0/myorg/datasets',
    { headers: { Authorization: `Bearer ${pbiToken}` } }
  );
  return data.value;
}

function buildAutosDax(country, startDate, endDate) {
  const [y0, m0, d0] = (startDate || '2025-10-01').split('-').map(Number);
  const [y1, m1, d1] = (endDate   || '2026-04-30').split('-').map(Number);

  if (country === 'GUATEMALA') {
    return `
      EVALUATE
      CALCULATETABLE(
        ADDCOLUMNS(
          SUMMARIZE('CY_Operational Dataflow',
            'Date'[CY Month Year],
            'Date'[CURRENT_YEAR_DATE]
          ),
          "plo",    [PLO$],
          "psc",    [PSC],
          "nlmN",   [NLM#],
          "nlmD",   [New Loan Amount],
          "stores", 157
        ),
        'CY_Operational Dataflow'[Country] = "Guatemala",
        'BARD PRODUCT_HIERARCHY'[CATEGORY_LEVEL2] = "Transportation",
        'BARD PRODUCT_HIERARCHY'[CATEGORY_LEVEL3] = "Land Vehicles",
        'Date'[CURRENT_YEAR_DATE] >= DATE(${y0},${m0},${d0}),
        'Date'[CURRENT_YEAR_DATE] <= DATE(${y1},${m1},${d1})
      )
      ORDER BY 'Date'[CURRENT_YEAR_DATE]`;
  }

  return `
    EVALUATE
    CALCULATETABLE(
      ADDCOLUMNS(
        SUMMARIZE('CY_Operational Dataflow',
          'Date'[CY Month Year],
          'Date'[CURRENT_YEAR_DATE]
        ),
        "plo",    [PLO$],
        "psc",    [PSC],
        "sales",  [SPIF],
        "cogs",   [SPIF] - [SGP],
        "sgp",    [SGP],
        "netRev", [PSC] + [SGP],
        "nlmN",   [NLM#],
        "nlmD",   [New Loan Amount],
        "delta",  [PLO$] - [Avg_NLM],
        "stores", 648
      ),
      'CY_Operational Dataflow'[Country] = "Mexico",
      'BARD PRODUCT_HIERARCHY'[CATEGORY_LEVEL2] = "Transportation",
      'BARD PRODUCT_HIERARCHY'[CATEGORY_LEVEL3] = "Land Vehicles",
      'Date'[CURRENT_YEAR_DATE] >= DATE(${y0},${m0},${d0}),
      'Date'[CURRENT_YEAR_DATE] <= DATE(${y1},${m1},${d1})
    )
    ORDER BY 'Date'[CURRENT_YEAR_DATE]`;
}

// ── MCP tool manifest ─────────────────────────────────────────────────────────

const TOOLS = [
  {
    name: 'execute_dax_query',
    description: 'Execute an arbitrary DAX query against the LATAM Autos Power BI dataset (ID: 4da96e14-b43c-470d-b4d9-4b8dff4b0ad2). Runs under the authenticated user\'s PBI permissions.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'DAX query string to execute' }
      },
      required: ['query']
    }
  },
  {
    name: 'get_autos_dashboard',
    description: 'Retrieve LATAM Autos financial and operational metrics (PLO, PSC, Sales, Net Revenue, NLM, Delta) for the requested country and date range.',
    inputSchema: {
      type: 'object',
      properties: {
        country:   { type: 'string', enum: ['MEXICO', 'GUATEMALA'], description: 'Country to retrieve data for' },
        startDate: { type: 'string', description: 'Start date YYYY-MM-DD (default: 2025-10-01)' },
        endDate:   { type: 'string', description: 'End date   YYYY-MM-DD (default: 2026-04-30)' }
      },
      required: ['country']
    }
  },
  {
    name: 'list_datasets',
    description: 'List all Power BI datasets the current user has access to in their default workspace.',
    inputSchema: { type: 'object', properties: {} }
  }
];

// ── MCP dispatch ──────────────────────────────────────────────────────────────

async function handleMcpMethod(method, params, pbiToken) {
  switch (method) {
    case 'initialize':
      return {
        protocolVersion: '2024-11-05',
        capabilities:    { tools: {} },
        serverInfo:      { name: 'ezcorp-pbi-mcp', version: '1.0.0' }
      };

    case 'tools/list':
      return { tools: TOOLS };

    case 'tools/call': {
      const { name: toolName, arguments: args = {} } = params || {};

      if (toolName === 'execute_dax_query') {
        if (!args.query) throw mcpErr(-32602, 'Missing required argument: query');
        const rows = await executeDaxQuery(pbiToken, args.query);
        return { content: [{ type: 'text', text: JSON.stringify(rows, null, 2) }] };
      }

      if (toolName === 'get_autos_dashboard') {
        if (!args.country) throw mcpErr(-32602, 'Missing required argument: country');
        const dax  = buildAutosDax(args.country, args.startDate, args.endDate);
        const rows = await executeDaxQuery(pbiToken, dax);
        return { content: [{ type: 'text', text: JSON.stringify(rows, null, 2) }] };
      }

      if (toolName === 'list_datasets') {
        const datasets = await listDatasets(pbiToken);
        return { content: [{ type: 'text', text: JSON.stringify(datasets, null, 2) }] };
      }

      throw mcpErr(-32601, `Unknown tool: ${toolName}`);
    }

    case 'notifications/initialized':
      return null; // no response for notifications

    default:
      throw mcpErr(-32601, `Method not found: ${method}`);
  }
}

function mcpErr(code, message) {
  const e = new Error(message);
  e.mcpCode = code;
  return e;
}

// ── Azure Function handler ────────────────────────────────────────────────────

module.exports = async function (context, req) {
  const userToken = req.headers['x-ms-token-aad-access-token'];
  if (!userToken) {
    context.res = {
      status: 401,
      headers: { 'Content-Type': 'application/json', 'WWW-Authenticate': 'Bearer' },
      body: { error: 'Unauthorized — AD login required' }
    };
    return;
  }

  let pbiToken;
  try {
    pbiToken = await getPbiToken(userToken);
  } catch (err) {
    context.log.error('OBO token exchange failed:', err.message);
    context.res = {
      status: 403,
      headers: { 'Content-Type': 'application/json' },
      body: { error: 'Unable to obtain Power BI token. Ensure the user has PBI access and the app has Dataset.Read.All delegated permission.' }
    };
    return;
  }

  const { jsonrpc, id, method, params } = req.body || {};

  if (jsonrpc !== '2.0' || !method) {
    context.res = {
      status: 400,
      headers: { 'Content-Type': 'application/json' },
      body: { jsonrpc: '2.0', id: id ?? null, error: { code: -32600, message: 'Invalid Request — expected JSON-RPC 2.0' } }
    };
    return;
  }

  try {
    const result = await handleMcpMethod(method, params, pbiToken);

    // Notifications have no response body
    if (result === null) {
      context.res = { status: 204 };
      return;
    }

    context.res = {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: { jsonrpc: '2.0', id, result }
    };
  } catch (err) {
    context.log.error('MCP error:', err.message);
    context.res = {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
      body: {
        jsonrpc: '2.0',
        id,
        error: { code: err.mcpCode ?? -32603, message: err.message }
      }
    };
  }
};

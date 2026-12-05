function parseSharePointSiteUrl(siteUrl) {
  const raw = String(siteUrl || '').trim();
  if (!raw) throw new Error('SharePoint Site URL is required.');
  let parsed;
  try {
    parsed = new URL(raw);
  } catch (e) {
    throw new Error('Invalid SharePoint Site URL.');
  }
  const hostname = parsed.hostname;
  const sitePath = parsed.pathname.replace(/\/+$/, '') || '/';
  return { hostname, sitePath };
}

function matchesPattern(fileName, pattern = '*.xlsx') {
  const name = String(fileName || '');
  if (!/\.(xlsx|xlsm)$/i.test(name)) return false;
  const cleanPattern = String(pattern || '*.xlsx').trim();
  if (!cleanPattern || cleanPattern === '*') return true;

  const escaped = cleanPattern
    .replace(/[.+^${}()|[\]\\]/g, '\\$&')
    .replace(/\*/g, '.*')
    .replace(/\?/g, '.');
  const regex = new RegExp(`^${escaped}$`, 'i');
  return regex.test(name);
}

function buildFolderChildrenUrl(hostname, sitePath, folderPath) {
  const siteSegment = sitePath === '/' ? `${hostname}:` : `${hostname}:${sitePath}:`;
  const cleanFolder = String(folderPath || '/').trim().replace(/^\/+|\/+$/g, '');
  if (!cleanFolder) {
    return `https://graph.microsoft.com/v1.0/sites/${siteSegment}/drive/root/children?$top=100`;
  }
  const encodedPath = cleanFolder.split('/').map(encodeURIComponent).join('/');
  return `https://graph.microsoft.com/v1.0/sites/${siteSegment}/drive/root:/${encodedPath}:/children?$top=100`;
}

async function graphFetchJson(url, token) {
  const res = await fetch(url, {
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/json'
    }
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const msg = data?.error?.message || res.statusText || 'SharePoint Graph request failed';
    throw new Error(`SharePoint API (${res.status}): ${msg}`);
  }
  return data;
}

async function listMatchingSharePointFiles({ siteUrl, folderPath = '/', filePattern = '*.xlsx', graphToken = '' }) {
  const token = String(graphToken || process.env.MS_GRAPH_TOKEN || '').trim();
  if (!token) {
    throw new Error('Microsoft Graph access token is required for direct SharePoint sync (or use the Power Automate Webhook URL).');
  }

  const { hostname, sitePath } = parseSharePointSiteUrl(siteUrl);
  const url = buildFolderChildrenUrl(hostname, sitePath, folderPath);
  const data = await graphFetchJson(url, token);

  const items = Array.isArray(data.value) ? data.value : [];
  const matching = items
    .filter((item) => item.file && matchesPattern(item.name, filePattern))
    .sort((a, b) => new Date(b.lastModifiedDateTime || 0) - new Date(a.lastModifiedDateTime || 0));

  return {
    totalInFolder: items.filter((i) => i.file).length,
    files: matching.map((item) => ({
      id: item.id,
      name: item.name,
      size: item.size,
      lastModifiedDateTime: item.lastModifiedDateTime,
      downloadUrl: item['@microsoft.graph.downloadUrl'] || ''
    }))
  };
}

async function testSharePointConnection(params) {
  const result = await listMatchingSharePointFiles(params);
  return {
    ok: true,
    filesFound: result.files.length,
    totalInFolder: result.totalInFolder,
    latestFile: result.files[0] || null
  };
}

async function downloadLatestSharePointFile({ siteUrl, folderPath, filePattern, graphToken }) {
  const token = String(graphToken || process.env.MS_GRAPH_TOKEN || '').trim();
  const list = await listMatchingSharePointFiles({ siteUrl, folderPath, filePattern, graphToken: token });
  if (!list.files.length) {
    throw new Error(`No files matching "${filePattern || '*.xlsx'}" found in "${folderPath || '/'}".`);
  }

  const latest = list.files[0];
  let buffer;

  if (latest.downloadUrl) {
    const fileRes = await fetch(latest.downloadUrl);
    if (!fileRes.ok) throw new Error(`Failed to download "${latest.name}" (${fileRes.status}).`);
    buffer = Buffer.from(await fileRes.arrayBuffer());
  } else {
    const { hostname, sitePath } = parseSharePointSiteUrl(siteUrl);
    const siteSegment = sitePath === '/' ? `${hostname}:` : `${hostname}:${sitePath}:`;
    const contentUrl = `https://graph.microsoft.com/v1.0/sites/${siteSegment}/drive/items/${encodeURIComponent(latest.id)}/content`;
    const fileRes = await fetch(contentUrl, {
      headers: { Authorization: `Bearer ${token}` }
    });
    if (!fileRes.ok) throw new Error(`Failed to download "${latest.name}" (${fileRes.status}).`);
    buffer = Buffer.from(await fileRes.arrayBuffer());
  }

  return {
    fileName: latest.name,
    lastModifiedDateTime: latest.lastModifiedDateTime,
    buffer
  };
}

module.exports = {
  parseSharePointSiteUrl,
  matchesPattern,
  testSharePointConnection,
  downloadLatestSharePointFile
};

import http from "node:http";
import { existsSync, readFileSync } from "node:fs";
import { Readable } from "node:stream";

loadDotEnv();

const env = {
  port: Number(process.env.PORT || 8787),
  tenantId: requiredEnv("TENANT_ID"),
  clientId: requiredEnv("CLIENT_ID"),
  clientSecret: requiredEnv("CLIENT_SECRET"),
  sharePointHostname: requiredEnv("SHAREPOINT_HOSTNAME"),
  sharePointSitePath: requiredEnv("SHAREPOINT_SITE_PATH"),
  sharePointLibraryName: process.env.SHAREPOINT_LIBRARY_NAME || "Documents",
  sharePointFolderPath: process.env.SHAREPOINT_FOLDER_PATH || "",
  corsAllowedOrigins: (process.env.CORS_ALLOWED_ORIGINS || "http://localhost:8080")
    .split(",")
    .map((origin) => origin.trim())
    .filter(Boolean)
};

const graphRoot = "https://graph.microsoft.com/v1.0";
const tokenUrl = `https://login.microsoftonline.com/${env.tenantId}/oauth2/v2.0/token`;

let tokenCache = null;
let siteCache = null;
let driveCache = null;
const requestLog = new Map();

const server = http.createServer(async (req, res) => {
  try {
    applyCors(req, res);

    if (req.method === "OPTIONS") {
      res.writeHead(204);
      res.end();
      return;
    }

    if (!rateLimit(req, res)) {
      return;
    }

    const url = new URL(req.url, `http://${req.headers.host}`);

    if (req.method === "GET" && url.pathname === "/api/health") {
      sendJson(res, 200, { ok: true });
      return;
    }

    if (req.method === "GET" && url.pathname === "/api/folder") {
      const folderId = url.searchParams.get("folderId") || "";
      const result = await getFolder(folderId);
      sendJson(res, 200, result);
      return;
    }

    if (req.method === "GET" && url.pathname === "/api/pdf") {
      const id = url.searchParams.get("id") || "";
      await streamPdf(res, id);
      return;
    }

    sendJson(res, 404, { error: "Not found" });
  } catch (error) {
    console.error(error);
    sendJson(res, error.status || 500, { error: error.message || "Server error" });
  }
});

server.listen(env.port, () => {
  console.log(`Sil Archive API listening on http://localhost:${env.port}`);
});

async function getFolder(folderId) {
  const drive = await getDrive();
  const endpoint = folderId
    ? `/drives/${drive.id}/items/${encodeURIComponent(folderId)}/children`
    : configuredFolderChildrenEndpoint(drive.id);

  const items = await listDriveChildren(endpoint);
  return {
    label: folderId ? "Folder" : env.sharePointFolderPath || env.sharePointLibraryName,
    items: items
      .filter((item) => item.folder || isPdf(item))
      .map(toArchiveItem)
  };
}

function configuredFolderChildrenEndpoint(driveId) {
  const folderPath = trimSlashes(env.sharePointFolderPath);

  if (!folderPath) {
    return `/drives/${driveId}/root/children`;
  }

  return `/drives/${driveId}/root:/${encodePath(folderPath)}:/children`;
}

async function listDriveChildren(endpoint) {
  const select = "$select=id,name,size,file,folder,lastModifiedDateTime,webUrl,parentReference";
  const separator = endpoint.includes("?") ? "&" : "?";
  let nextUrl = `${endpoint}${separator}${select}&$top=200`;
  const items = [];

  while (nextUrl) {
    const response = await graphGet(nextUrl);
    items.push(...(response.value || []));
    nextUrl = response["@odata.nextLink"] || "";
  }

  return items;
}

async function streamPdf(res, id) {
  if (!id || id.length > 300) {
    throw httpError(400, "Missing or invalid PDF id.");
  }

  const drive = await getDrive();
  const metadata = await graphGet(`/drives/${drive.id}/items/${encodeURIComponent(id)}?$select=id,name,file,size`);

  if (!isPdf(metadata)) {
    throw httpError(400, "Requested item is not a PDF.");
  }

  const token = await getAccessToken();
  const response = await fetch(`${graphRoot}/drives/${drive.id}/items/${encodeURIComponent(id)}/content`, {
    headers: {
      Authorization: `Bearer ${token}`
    },
    redirect: "follow"
  });

  if (!response.ok) {
    const detail = await response.text();
    throw httpError(response.status, detail || response.statusText);
  }

  res.writeHead(200, {
    "Content-Type": "application/pdf",
    "Content-Disposition": `inline; filename="${sanitizeFilename(metadata.name)}"`,
    "Cache-Control": "private, max-age=300",
    "X-Content-Type-Options": "nosniff"
  });

  Readable.fromWeb(response.body).pipe(res);
}

async function getDrive() {
  if (driveCache) {
    return driveCache;
  }

  const site = await getSite();
  const response = await graphGet(`/sites/${site.id}/drives?$select=id,name,webUrl`);
  const libraryName = env.sharePointLibraryName.toLowerCase();
  const drive = response.value.find((item) => item.name.toLowerCase() === libraryName)
    || response.value[0];

  if (!drive) {
    throw httpError(500, "No SharePoint document libraries were found.");
  }

  driveCache = drive;
  return drive;
}

async function getSite() {
  if (siteCache) {
    return siteCache;
  }

  const sitePath = normalizeSitePath(env.sharePointSitePath);
  siteCache = await graphGet(`/sites/${env.sharePointHostname}:${sitePath}?$select=id,webUrl,name`);
  return siteCache;
}

async function graphGet(endpointOrUrl) {
  const token = await getAccessToken();
  const url = endpointOrUrl.startsWith("https://")
    ? endpointOrUrl
    : `${graphRoot}${endpointOrUrl}`;

  for (let attempt = 1; attempt <= 4; attempt += 1) {
    const response = await fetch(url, {
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: "application/json"
      }
    });

    if (response.ok) {
      return response.json();
    }

    const detail = await response.text();

    if ((response.status === 429 || response.status === 503) && attempt < 4) {
      const retryAfter = Number(response.headers.get("Retry-After"));
      const waitMs = Number.isFinite(retryAfter) && retryAfter > 0
        ? retryAfter * 1000
        : attempt * 2500;
      await delay(waitMs);
      continue;
    }

    throw httpError(response.status, detail || response.statusText);
  }

  throw httpError(502, "Microsoft Graph request failed after retries.");
}

async function getAccessToken() {
  if (tokenCache && tokenCache.expiresAt > Date.now() + 60000) {
    return tokenCache.accessToken;
  }

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded"
    },
    body: new URLSearchParams({
      client_id: env.clientId,
      client_secret: env.clientSecret,
      grant_type: "client_credentials",
      scope: "https://graph.microsoft.com/.default"
    }).toString()
  });

  if (!response.ok) {
    const detail = await response.text();
    throw httpError(response.status, `Token request failed: ${detail}`);
  }

  const token = await response.json();
  tokenCache = {
    accessToken: token.access_token,
    expiresAt: Date.now() + Number(token.expires_in || 3600) * 1000
  };

  return tokenCache.accessToken;
}

function toArchiveItem(item) {
  return {
    id: item.id,
    name: item.name,
    type: item.folder ? "folder" : "pdf",
    childCount: item.folder?.childCount ?? null,
    size: item.size ?? null,
    lastModifiedDateTime: item.lastModifiedDateTime || null,
    webUrl: item.webUrl || null
  };
}

function applyCors(req, res) {
  const origin = req.headers.origin;

  if (origin && env.corsAllowedOrigins.includes(origin)) {
    res.setHeader("Access-Control-Allow-Origin", origin);
    res.setHeader("Vary", "Origin");
  }

  res.setHeader("Access-Control-Allow-Methods", "GET, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Accept");
}

function rateLimit(req, res) {
  const ip = req.headers["x-forwarded-for"]?.split(",")[0]?.trim() || req.socket.remoteAddress || "unknown";
  const now = Date.now();
  const windowMs = 60000;
  const maxRequests = 180;
  const hits = requestLog.get(ip)?.filter((timestamp) => now - timestamp < windowMs) || [];

  if (hits.length >= maxRequests) {
    sendJson(res, 429, { error: "Too many requests. Please slow down." });
    return false;
  }

  hits.push(now);
  requestLog.set(ip, hits);
  return true;
}

function sendJson(res, status, payload) {
  res.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });
  res.end(JSON.stringify(payload));
}

function httpError(status, message) {
  const error = new Error(message);
  error.status = status;
  return error;
}

function requiredEnv(name) {
  const value = process.env[name];

  if (!value) {
    throw new Error(`Missing required environment variable: ${name}`);
  }

  return value;
}

function loadDotEnv() {
  const path = new URL(".env", import.meta.url);

  if (!existsSync(path)) {
    return;
  }

  const lines = readFileSync(path, "utf8").split(/\r?\n/);

  for (const line of lines) {
    const trimmed = line.trim();

    if (!trimmed || trimmed.startsWith("#")) {
      continue;
    }

    const equalsIndex = trimmed.indexOf("=");

    if (equalsIndex === -1) {
      continue;
    }

    const name = trimmed.slice(0, equalsIndex).trim();
    const rawValue = trimmed.slice(equalsIndex + 1).trim();
    const value = rawValue.replace(/^['"]|['"]$/g, "");

    if (name && !process.env[name]) {
      process.env[name] = value;
    }
  }
}

function isPdf(item) {
  return item.file && item.name?.toLowerCase().endsWith(".pdf");
}

function normalizeSitePath(path) {
  const trimmed = path.trim();
  return trimmed.startsWith("/") ? trimmed : `/${trimmed}`;
}

function trimSlashes(value) {
  return value.replace(/^\/+|\/+$/g, "");
}

function encodePath(path) {
  return trimSlashes(path)
    .split("/")
    .map(encodeURIComponent)
    .join("/");
}

function sanitizeFilename(name) {
  return String(name || "archive.pdf").replace(/["\\\r\n]/g, "_");
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

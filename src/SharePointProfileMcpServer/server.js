import http from "node:http";
import { ConfidentialClientApplication } from "@azure/msal-node";

const port = Number(process.env.PORT || 8080);
const tenantId = required("TENANT_ID");
const clientId = required("APP_CLIENT_ID");
const clientSecret = required("APP_CLIENT_SECRET");
const sharePointRootSiteUrl = trimEnd(required("SHAREPOINT_ROOT_SITE_URL"), "/");
const requiredScope = process.env.REQUIRED_SCOPE || "SharePoint.MCP.Read";

const cca = new ConfidentialClientApplication({
  auth: {
    clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    clientSecret,
  },
});

const server = http.createServer(async (req, res) => {
  try {
    if (req.method === "GET" && req.url === "/health") {
      return sendJson(res, 200, { status: "ok" });
    }

    if (req.url !== "/mcp") {
      return sendJson(res, 404, { error: "not_found" });
    }

    if (req.method === "GET") {
      res.writeHead(405, { Allow: "POST" });
      return res.end();
    }

    if (req.method !== "POST") {
      return sendJson(res, 405, { error: "method_not_allowed" });
    }

    const body = await readJson(req);

    if (!body.id && typeof body.method === "string" && body.method.startsWith("notifications/")) {
      res.writeHead(202);
      return res.end();
    }

    if (body.method === "initialize") {
      return sendJson(res, 200, {
        jsonrpc: "2.0",
        id: body.id,
        result: {
          protocolVersion: "2025-06-18",
          capabilities: { tools: {} },
          serverInfo: { name: "sharepoint-profile-mcp-server", version: "1.0.0" },
        },
      });
    }

    if (body.method === "tools/list") {
      return sendJson(res, 200, {
        jsonrpc: "2.0",
        id: body.id,
        result: {
          tools: [
            {
              name: "get_sharepoint_profile",
              description: "Return the signed-in user's SharePoint user profile and Graph /me profile using delegated OBO.",
              inputSchema: {
                type: "object",
                properties: {},
                additionalProperties: false,
              },
            },
            {
              name: "get_secure_status",
              description: "Return a simple authorization status for compatibility with the original SecureMcpDemo test.",
              inputSchema: {
                type: "object",
                properties: {},
                additionalProperties: false,
              },
            },
          ],
        },
      });
    }

    if (body.method === "tools/call") {
      const name = body.params?.name;
      const bearer = getBearer(req);

      if (name === "get_secure_status") {
        const claims = decodeJwtPayload(bearer);
        return sendToolResult(res, body.id, {
          status: "authorized",
          message: "Secure MCP authorization succeeded.",
          audience: claims.aud,
          scopes: claims.scp,
        });
      }

      if (name === "get_sharepoint_profile") {
        const profile = await getProfileAsync(bearer);
        return sendToolResult(res, body.id, profile);
      }

      return sendJson(res, 200, {
        jsonrpc: "2.0",
        id: body.id,
        error: { code: -32602, message: `Unknown tool: ${name}` },
      });
    }

    return sendJson(res, 200, {
      jsonrpc: "2.0",
      id: body.id,
      error: { code: -32601, message: `Unknown method: ${body.method}` },
    });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    console.error("request failed", message);
    return sendJson(res, 200, {
      jsonrpc: "2.0",
      id: null,
      error: { code: -32000, message },
    });
  }
});

server.listen(port, () => console.log(`SharePoint profile MCP server listening on ${port}`));

async function getProfileAsync(userAssertion) {
  const ups = await tryFetchUpsAsync(userAssertion);
  const graph = await tryFetchGraphAsync(userAssertion);
  return {
    name: ups.preferredName || graph.displayName || null,
    firstName: graph.givenName || null,
    email: graph.mail || graph.userPrincipalName || null,
    jobTitle: ups.jobTitle || graph.jobTitle || null,
    responsibilities: ups.responsibilities || [],
    pastProjects: ups.pastProjects || [],
    interests: ups.interests || [],
    country: ups.country || graph.country || graph.usageLocation || null,
    sources: {
      sharePointUserProfile: ups.ok,
      graphMe: graph.ok,
    },
  };
}

async function tryFetchUpsAsync(userAssertion) {
  try {
    const spResource = new URL(sharePointRootSiteUrl).origin;
    const token = await cca.acquireTokenOnBehalfOf({
      oboAssertion: userAssertion,
      scopes: [`${spResource}/.default`],
    });
    const response = await fetch(`${sharePointRootSiteUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`, {
      headers: {
        Authorization: `Bearer ${token.accessToken}`,
        Accept: "application/json;odata=nometadata",
      },
    });
    if (!response.ok) throw new Error(`SharePoint UPS returned ${response.status}: ${await response.text()}`);
    const json = await response.json();
    const props = new Map();
    for (const item of json.UserProfileProperties || []) {
      if (item.Key && item.Value) props.set(String(item.Key).toLowerCase(), String(item.Value));
    }
    const single = (name) => props.get(name.toLowerCase()) || null;
    const multi = (name) => {
      const value = single(name);
      return value ? value.split("|").map((v) => v.trim()).filter(Boolean) : [];
    };
    return {
      ok: true,
      preferredName: single("PreferredName"),
      jobTitle: single("SPS-JobTitle"),
      responsibilities: multi("SPS-Responsibility"),
      pastProjects: multi("SPS-PastProjects"),
      interests: multi("SPS-Interests"),
      country: single("IntranetCountry"),
    };
  } catch (err) {
    console.warn("SharePoint profile lookup failed", err instanceof Error ? err.message : err);
    return { ok: false };
  }
}

async function tryFetchGraphAsync(userAssertion) {
  try {
    const token = await cca.acquireTokenOnBehalfOf({
      oboAssertion: userAssertion,
      scopes: ["https://graph.microsoft.com/.default"],
    });
    const response = await fetch("https://graph.microsoft.com/v1.0/me?$select=displayName,givenName,mail,userPrincipalName,jobTitle,country,usageLocation", {
      headers: {
        Authorization: `Bearer ${token.accessToken}`,
        Accept: "application/json",
      },
    });
    if (!response.ok) throw new Error(`Graph /me returned ${response.status}: ${await response.text()}`);
    return { ok: true, ...(await response.json()) };
  } catch (err) {
    console.warn("Graph profile lookup failed", err instanceof Error ? err.message : err);
    return { ok: false };
  }
}

function getBearer(req) {
  const header = req.headers.authorization || "";
  if (!header.toLowerCase().startsWith("bearer ")) throw new Error("Missing bearer token from OAuth identity passthrough.");
  const token = header.slice("bearer ".length).trim();
  if (!token) throw new Error("Empty bearer token.");
  const claims = decodeJwtPayload(token);
  if (requiredScope && !String(claims.scp || "").split(" ").includes(requiredScope)) {
    throw new Error(`Bearer token missing required scope ${requiredScope}.`);
  }
  return token;
}

function decodeJwtPayload(token) {
  const parts = token.split(".");
  if (parts.length < 2) return {};
  return JSON.parse(Buffer.from(parts[1].replace(/-/g, "+").replace(/_/g, "/"), "base64url").toString("utf8"));
}

function sendToolResult(res, id, value) {
  return sendJson(res, 200, {
    jsonrpc: "2.0",
    id,
    result: {
      content: [{ type: "text", text: JSON.stringify(value, null, 2) }],
      structuredContent: value,
    },
  });
}

function sendJson(res, status, value) {
  res.writeHead(status, { "Content-Type": "application/json" });
  res.end(JSON.stringify(value));
}

async function readJson(req) {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const raw = Buffer.concat(chunks).toString("utf8");
  return raw ? JSON.parse(raw) : {};
}

function trimEnd(value, suffix) {
  return value.endsWith(suffix) ? value.slice(0, -suffix.length) : value;
}

function required(name) {
  const value = process.env[name];
  if (!value) throw new Error(`Missing required environment variable: ${name}`);
  return value;
}

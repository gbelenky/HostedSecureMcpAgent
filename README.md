# HostedSecureMcpAgent

A **Microsoft Foundry** agent that reads the signed-in user's **SharePoint / Microsoft Graph profile**
through a custom, Entra-protected **MCP server**, using **OAuth identity pass-through + On-Behalf-Of (OBO)**
so the profile is always read **as that user** — the agent never handles raw tokens.

The MCP server is an **Azure Functions (.NET 10 isolated)** app built on the official
[Azure Functions MCP extension](https://learn.microsoft.com/azure/azure-functions/functions-bindings-mcp).

> **Deep dive:** all Entra / Foundry identifiers, the consent model, publishing for governance
> (Entra Agent ID), connection reset, and troubleshooting live in the single authoritative, live-verified
> guide: **[docs/mcp-obo-hosted-agent-guide.md](docs/mcp-obo-hosted-agent-guide.md)**. This README is the
> entry point; the guide is the source of truth for all identifiers.

## Architecture

```
User ─▶ Foundry hosted agent "HostedSecureMcpAgent" (.NET 10 container, gpt-4o)
          │  loads Foundry Toolbox "SharePointToolBox" (AddFoundryToolboxes)
          ▼
        Foundry Toolbox proxy  {endpoint}/toolboxes/SharePointToolBox/mcp
          │  binds connection "SharePointProfile" (OAuth2); per-user identity pass-through
          ▼
        Azure Functions MCP server (func-mcp-profile-27277)
          │  On-Behalf-Of exchange
          ▼
        SharePoint User Profile (UPS)  +  Microsoft Graph /me
```

- **Deployed shape:** a **hosted (`kind: hosted`) .NET 10 container agent** that loads the Foundry
  **Toolbox `SharePointToolBox`** via `AddFoundryToolboxes` (see `src/HostedSecureMcpAgent/Program.cs`).
  The toolbox binds the Foundry connection `SharePointProfile`, and the Foundry platform brokers each tool
  call with the user's per-user OAuth token (**identity pass-through / OBO**). Deployed with **`azd`**.
- **Critical:** OBO pass-through works **only** through a Foundry Toolbox — **never** an inline
  in-container MCP tool, which would execute as the container's managed identity and never see the user's
  token. See the guide's *"Critical finding — use a TOOLBOX"*.
- **Local-only mode:** `USE_DIRECT_MCP` attaches the local MCP server directly as agent tools with a
  developer-identity bearer (no toolbox, no pass-through) for fully-local testing.

## Components

| Path | Role |
| --- | --- |
| [src/FunctionsProfileMcpServer](src/FunctionsProfileMcpServer) | **Canonical MCP server** — Azure Functions .NET 10 isolated; does the OBO exchange. |
| [src/HostedSecureMcpAgent](src/HostedSecureMcpAgent) | **Hosted .NET 10 container agent** — loads the Foundry Toolbox in production; also supports local direct-MCP testing (`USE_DIRECT_MCP`). (csproj is named `foundry-toolbox-server-side.csproj`.) |
| [infra](infra) | Bicep for the Function app, storage, App Insights, and AI project connection. |
| [azure.yaml](azure.yaml) | `azd` config: the hosted agent service, the `gpt-4o` deployment, and the Foundry Toolbox `SharePointToolBox`. |

### MCP tools

| Tool | Description |
| --- | --- |
| `get_sharepoint_profile` | Returns the signed-in user's SharePoint UPS + Graph `/me` profile via delegated OBO. |
| `get_secure_status` | Returns a simple authorization status (audience + scopes from the bearer) for a lightweight connectivity/consent check. |

## Local development

The MCP server runs fully locally (Azurite + `func start`); the agent can run against Foundry or **fully
locally** via `USE_DIRECT_MCP`. Prereq: **.NET 10 SDK**, **Azure Functions Core Tools ≥ 4.0.7030**, and
`az login` in the demo tenant.

```powershell
# 1. Storage emulator + MCP server
npx --yes azurite --silent --location .azurite            # terminal 1
cd src/FunctionsProfileMcpServer; func start              # terminal 2
# MCP endpoint: http://localhost:7071/runtime/webhooks/mcp  (Streamable HTTP)

# 2. Agent in direct-MCP mode
cd src/HostedSecureMcpAgent
Copy-Item .env.example .env    # first time only; values are non-secret
dotnet run                                                # terminal 3

# 3. Test (x-agent-user-id fallback is auto-registered in direct mode)
curl -H "Content-Type: application/json" -H "x-agent-user-id: local-dev-user" `
  -d '{"input":"get my SharePoint profile","stream":false}' http://localhost:8088/responses
```

One-click alternative: **VS Code → Run Task → "Start Local Stack + Inspector"**, or **Run and Debug →
"Debug Agent + MCP Server"** (F5). See [.vscode/tasks.json](.vscode/tasks.json) and
[.vscode/launch.json](.vscode/launch.json).

### Testing the MCP server directly

- **MCP Inspector:** `npx @modelcontextprotocol/inspector` → Streamable HTTP →
  `http://localhost:7071/runtime/webhooks/mcp` → connect → list/run tools.
- **VS Code / Copilot:** start the `local-profile-mcp` server from [.vscode/mcp.json](.vscode/mcp.json).
- **Raw JSON-RPC:** `initialize` (capture the `Mcp-Session-Id` header), send `notifications/initialized`,
  then `tools/call`.

### Local OBO vs deployed

The local developer-identity fallback gets a downstream token **directly** and does **not** exercise OBO.
To run the genuine exchange locally, set `AZURE_TENANT_ID`, `OBO_CLIENT_ID`, `OBO_CLIENT_SECRET` in
`src/FunctionsProfileMcpServer/local.settings.json` and forward a user-assertion bearer
(`az account get-access-token --resource api://<OBO_CLIENT_ID>`).

> ⚠️ **Local dev currently uses the earlier API app (`5ffeb964…`)**, while the **deployed** agent uses the
> v2 app. Use the guide's **Reference values** table as the single source of truth and align local configs
> before relying on OBO locally. `local.settings.json` is git-ignored — never commit it.

### Key local settings (MCP server)

| Setting | Purpose |
| --- | --- |
| `SHAREPOINT_ROOT_SITE_URL` | SharePoint root site for the UPS lookup. If empty, only Graph `/me` is used. |
| `REQUIRED_SCOPE` | If set, `get_secure_status` requires this scope in the bearer. |
| `AZURE_TENANT_ID` / `OBO_CLIENT_ID` / `OBO_CLIENT_SECRET` | Enable the real client-secret OBO branch locally. |

## Deploy

```powershell
# MCP server (Azure Functions)
cd src/FunctionsProfileMcpServer
func azure functionapp publish func-mcp-profile-27277 --dotnet-version 10.0

# Hosted agent + Foundry Toolbox (from repo root)
az login
azd up            # provisions (creates the Toolbox from azure.yaml) + deploys the container agent
# or: azd deploy  # rebuild + re-version the hosted agent only
```

The Foundry Toolbox `SharePointToolBox` is declared in [azure.yaml](azure.yaml) and created/updated at
`azd provision`; confirm its default version exposes exactly one `mcp` tool bound to
`project_connection_id: SharePointProfile` before deploying (portal **Toolboxes** blade or the toolboxes
data-plane API — see the [guide](docs/mcp-obo-hosted-agent-guide.md)).

In Azure, the Function app uses `host.json` → `webhookAuthorizationLevel: Anonymous` (no system key); auth
is enforced by the forwarded bearer + `REQUIRED_SCOPE`, and OBO signs its client assertion with a
managed-identity federated credential (no client secret in the cloud path). Full Entra/Foundry setup,
consent model, and governance (publish → Entra Agent ID) are in the
[guide](docs/mcp-obo-hosted-agent-guide.md).

> **Governed (MCAPS/SFI) tenants:** the Function runs on Flex Consumption, which needs a **reachable**
> storage account. SFI policy forces `publicNetworkAccess: Disabled` on storage, so the host can only start
> if the storage is reached over **private endpoints** with the Function on **VNet integration**. If the
> agent narrates *"Calling the tool…"* but returns no profile and no consent card, the MCP server is almost
> certainly unreachable — see *Troubleshooting → MCP server unreachable* in the
> [guide](docs/mcp-obo-hosted-agent-guide.md) for the exact fix.

## Consent UX (deployed agent)

On first tool use, Foundry runs a one-time per-user connection sign-in and surfaces a link in the chat
(unavoidable per user; see the guide). Screenshots from the running agent:

| | |
| --- | --- |
| Chat consent prompt | ![Chat consent prompt](docs/assets/running-agent-consent-chat.png) |
| Confirmation required | ![Confirmation required](docs/assets/running-agent-confirmation-required.png) |
| Auth success | ![Auth success](docs/assets/running-agent-auth-success.png) |

**One-time post-consent retry (Playground only).** The screenshot below can appear **exactly once**, in the
Foundry **Playground**, on the very first tool call **immediately after** the connection sign-in completes —
`HTTP 400 (missing_required_parameter) Parameter: input`.

*Why it happens.* The tool exposes a single **optional** `input` argument (schema `{"type":"object","properties":{"input":…},"required":[]}`).
When the Playground auto-replays the tool call the instant consent is granted, that replay reaches the
Responses API in the brief window before the tool arguments are repopulated, so it submits without `input`
and the API rejects it. It is a transient artifact of the *consent → replay* handoff, **not** a bug in the
MCP server (the server never receives this call) and it does **not** recur on later turns.

*How it's handled.* The **Agent Client replays the request automatically** — the second attempt carries the
argument and the profile renders. If you're driving the Playground by hand, simply resend the same message
once. Outside the Playground (e.g. the **Call agent** path or a real hosted-agent client) this replay is
automatic and the error is not surfaced.

![Missing input error after consent](docs/assets/running-agent-missing-input-error.png)

*How often you'll re-consent.* After the first sign-in, the Toolbox connection stores the user's
**access + refresh token** (`offline_access` is requested), then **silently refreshes** the short-lived
access token as needed — you will **not** see the sign-in card again for the life of the refresh token.
With Entra defaults that means access tokens roll over roughly every **60–90 minutes** transparently, and the
connection keeps working for up to **~90 days** of activity before a fresh interactive sign-in is required.
The card returns earlier only if the refresh token is **revoked** (password reset, sign-out-everywhere,
admin revocation) or a **Conditional Access / token-lifetime policy** shortens it. These lifetimes are Entra
defaults and are tenant-configurable.

**Final result** — after the (auto-replayed) retry, the agent returns the full SharePoint + Graph profile:

![SharePoint/Graph profile returned in the Playground](docs/assets/running-agent-profile-result.png)

## Observability

The Function app exports OpenTelemetry to a **workspace-based** Application Insights component (writes to
the `App*` tables in the Log Analytics workspace). Query the workspace directly — the
`az monitor app-insights query --app …` path may return empty for workspace-based components:

```kusto
union AppRequests, AppTraces, AppDependencies, AppExceptions
| where TimeGenerated > ago(1h)
| where _ResourceId has 'appi-func-mcp-profile-27277'
| order by TimeGenerated desc
```

## Security

- The OBO **client secret** is a live credential. It belongs only in `local.settings.json` (local dev,
  git-ignored) or, in Azure, in Function App settings / Key Vault. Rotate it if it was ever exposed; prefer
  **.NET user-secrets** or **Key Vault** locally. Never commit or paste the value.
- The cloud OBO path is **secret-less** (managed-identity federated credential).

## License

Licensed under the [MIT License](LICENSE).

> **Disclaimer:** This is a personal project by **gbelenky**. It is **not** an official Microsoft
> product and is not endorsed by or affiliated with Microsoft. Provided "as is" without warranty.

## References

- [Microsoft Entra On-Behalf-Of flow](https://learn.microsoft.com/entra/identity-platform/v2-oauth2-on-behalf-of-flow)
- [Azure Functions MCP bindings](https://learn.microsoft.com/azure/azure-functions/functions-bindings-mcp)
- [Foundry agent identity concepts](https://learn.microsoft.com/azure/ai-foundry/agents/concepts/agent-identity)
- [MCP server authentication](https://learn.microsoft.com/azure/ai-foundry/agents/how-to/mcp-authentication)

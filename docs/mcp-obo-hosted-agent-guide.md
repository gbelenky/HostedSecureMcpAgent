# MCP + OBO for Hosted Agents — configure, publish (governance), and revoke

Authoritative, **live-verified** guide for three things:

1. [Correctly configure a *new* MCP server with OBO for a hosted agent](#part-1--configure-a-new-mcp-server-with-obo) (Entra + Foundry Toolbox)
1a. [Demo governance "B": publish the agent → Entra **Agent ID**](#part-1a--governance-demo-publish--entra-agent-id)
2. [Revoke the agent's access to the MCP server after publishing (via the Agent ID)](#part-2--revoke-the-agents-access-after-publishing)

All identifiers below are the **real** values in this repo's tenant, verified live (see the
before-publish snapshot in the session artifacts). This is the **single** end-to-end guide — Entra +
Function + connection + toolbox setup, admin-consent model, connection reset, and
publish/governance/revoke.

> ⚠️ **Secret hygiene:** the Function's `OBO_CLIENT_SECRET` (app `490c4511…`) is a **live** credential
> stored in the Function App settings (and, for local dev, in `src/FunctionsProfileMcpServer/local.settings.json`).
> Rotate it, move it to **.NET user-secrets** or **Key Vault**, and confirm `local.settings.json` is
> git-ignored. Never commit or paste the value.

---

## Reference values (this tenant)

| Thing | Value |
| --- | --- |
| Tenant | `cbe03044-c23b-46df-93a5-c018d51915d8` (MngEnv168112) |
| API / MCP-server app | **Secure MCP Demo API v2** — `490c4511-45ac-45d4-9847-61b6e45057b2` |
| Exposed scope (pass-through audience) | `api://490c4511-…/SharePoint.MCP.Read` (type **User**) |
| Downstream OBO perms | Graph `User.Read`; SharePoint `User.Read.All` (**admin-only**) — admin-consented `AllPrincipals` |
| MCP endpoint | `https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp` |
| Function OBO settings | `OBO_CLIENT_ID=490c4511-…`, `OBO_CLIENT_SECRET=<secret>`, `AZURE_TENANT_ID=cbe03044-…` |
| Foundry connection | `SharePointProfile` — `RemoteTool` / `OAuth2` (custom, bring-your-own client `490c4511`) |
| Connection redirect | `https://global.consent.azure-apim.net/redirect/4967e7bf…` (registered on `490c4511`) |
| Toolbox | `SharePointToolBox` — default **version 3** (single `mcp` tool → `SharePointProfile`, `require_approval: never`) |
| Agent | `HostedSecureMcpAgent` (**`kind: hosted`** / .NET `dotnet_10` container, `AddFoundryToolboxes`) |

---

## ⛑️ Critical finding — use a TOOLBOX, never an inline in-container MCP tool

**This is the whole game.** A hosted *code* agent **can** do MCP-connection OAuth pass-through (OBO) —
**but only through a Foundry Toolbox**, never through an MCP tool attached inline inside the container.

**Symptom of the wrong approach (inline tool):** In the Playground the agent returned **empty output
with `0` tokens**, no `mcp_*` spans, and the Azure Function was **never invoked** (App Insights: zero
`tools/call`).

**Root cause (proven live):** An inline MCP tool (`FoundryAITool.CreateMcpTool(...)` attached via
`tools:`) executes **inside the container**, which authenticates with its **Managed Identity**
(MSAL `system_assigned_managed_identity` cache). The signed-in user's delegated token is never
forwarded → the connection token is never minted → OBO cannot happen → empty output.

**Fix — register the MCP server as a Foundry Toolbox and load it with `AddFoundryToolboxes`.** The
Foundry platform hosts the toolbox behind a managed MCP proxy at
`{FOUNDRY_PROJECT_ENDPOINT}/toolboxes/{TOOLBOX_NAME}/mcp`. On each tool call the platform brokers the
call with the **connection's per-user OAuth token** (identity pass-through) and forwards it to the MCP
server, where the OBO exchange to Graph/SharePoint happens. The container never sees or hard-codes the
tool — it only names the toolbox.

```csharp
// Program.cs — production (hosted) path
AIAgent agent = new AIProjectClient(projectEndpoint, new DefaultAzureCredential())
    .AsAIAgent(model: deployment, instructions: "...", name: "HostedSecureMcpAgent",
               tools: null);              // NO inline tools in production

var builder = AgentHost.CreateBuilder(args);
builder.Services.AddFoundryResponses(agent);
builder.Services.AddFoundryToolboxes("SharePointToolBox");   // ← the ONLY OBO-capable path
builder.RegisterProtocol("responses", e => e.MapFoundryResponses());
```

Proven-working toolbox tool schema (`SharePointToolBox` version 3):

```json
{ "type": "mcp",
  "name": "SharePointProfile",
  "server_label": "SharePointProfile",
  "server_url": "https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp",
  "require_approval": "never",
  "project_connection_id": "SharePointProfile" }
```

Live result (Playground + `/…/responses` stream) — first use shows a **consent link in the chat**,
then (after authorizing) the real profile:

```
turn 1:  OAuthConsentRequestOutputItem  → "Sign in to SharePointProfile … Open consent"
turn 2:  SharePointProfile___get_sharepoint_profile (function → message)   ~1564 tokens
         "Name: Genady Belenky · Job Title: Cloud Solution Architect · …"
```

### First-use consent behaviour (important for the demo)

- The **connection sign-in is a real, per-user OAuth authorization-code flow** and **always surfaces
  as a link inside the chat** on first use (and again after the refresh token expires or consent is
  revoked). Admin consent on the **downstream** API permissions does **not** suppress it — those are
  two different consents (see the table below).
- `require_approval: never` only suppresses the **MCP tool-call approval gate** ("allow this tool to
  run"); it does **not** suppress the OAuth sign-in.
- **Authorizing ends the current turn** (the tool cannot run in the same turn as the sign-in). The
  turn that emitted the consent link fails its continuation with `HTTP 400 … missing required
  parameter: 'input'`. Handle it one of two ways:
  1. **Interactive (Playground):** tell the user to **enter the query again** after authorizing (the
     agent's instructions do this).
  2. **Programmatic client:** catch the consent-completed / `missing input` turn and **replay the
     original `input`** on the same conversation — no user retype needed.

### Deploy / reproduce

```powershell
az login
azd deploy --no-prompt          # builds the .NET container, versions the kind:hosted agent
```

The toolbox is created/updated out-of-band (portal **Toolboxes** blade or the toolboxes data-plane
API, `api-version=v1`). Confirm `SharePointToolBox` default version exposes exactly the one `mcp`
tool bound to `project_connection_id: SharePointProfile` before deploying.

---

## Part 1 — Configure a new MCP server with OBO

### The chain (who forwards what)

```
User ──signs in──> Foundry Playground / hosted agent
   │  connection consent #1: api://490c4511/SharePoint.MCP.Read  (pass-through)
   ▼
Connection "SharePointProfile" (OAuth2, RemoteTool)  ──forwards the user's SharePoint.MCP.Read bearer──>
   ▼
Azure Functions MCP server  /runtime/webhooks/mcp
   │  OBO exchange happens HERE (consent #2: downstream Graph/SharePoint)
   ▼
Microsoft Graph /me  +  SharePoint UPS   (as the signed-in user)
```

**Two distinct consents** — keep them straight when demoing:

| # | Consent | Surfaced where | Suppressed by |
| --- | --- | --- | --- |
| 1 | Connection sign-in `SharePoint.MCP.Read` (per-user authorization-code) | **Always** — as a **link inside the chat** on first use (and after refresh-token expiry/revoke) | **Nothing.** It is a per-user OAuth flow; the user must authorize once. `require_approval:never` does **not** suppress it |
| 2 | Downstream OBO (Graph/SharePoint) | **Never surfaced interactively** — the OBO exchange runs server-side in the Function | Admin consent / `AllPrincipals` downstream grants |

> Two separate things: consent #1 is the **connection sign-in** (unavoidable per-user link in chat);
> consent #2 is the **downstream OBO** to Graph/SharePoint. Admin-consenting the downstream perms only
> removes consent #2 — it does **not** remove the chat sign-in link. Because `User.Read.All` is
> **admin-consent-only**, **admin consent on the downstream perms is a hard prerequisite**. Plan for both.

### Step-by-step

1. **Entra — expose the API scope.** Register the API app, set `identifierUri`
   `api://<appId>`, and expose a **User** scope (`SharePoint.MCP.Read`). Add the **Azure CLI**
   (`04b07795-8ddb-461a-bbee-02f9e1bf7b46`) as a pre-authorized app if you want to mint assertions for
   local testing without a prompt.

   **Friendly consent strings (do this — it fixes the "scary" prompt).** The connection sign-in page
   renders each requested permission by its scope's **user-consent display name**. If that field is
   empty, the page falls back to the **raw scope string** (`api://490c4511-…/SharePoint.MCP.Read`),
   which is what makes the prompt look alarming. In **Expose an API → `SharePoint.MCP.Read` → Edit**,
   set (this is the right fix — *not* renaming the Identifier URI, which is breaking):

   | Field | Recommended value |
   | --- | --- |
   | Admin consent display name | Read your SharePoint and Microsoft 365 profile |
   | **User consent display name** | Read your SharePoint profile |
   | **User consent description** | Let this app read your SharePoint and Microsoft 365 profile on your behalf. |
   | State | Enabled |

   After saving, the line reads *"Read your SharePoint profile"* instead of the GUID URI. Complement
   with **Publisher verification** + **Branding** (logo, ToS/Privacy URLs) to drop the "unverified
   publisher" warning. Inspect current values: `az ad app show --id 490c4511-… --query "api.oauth2PermissionScopes"`.

2. **Entra — add downstream OBO permissions** the tools need (Graph `User.Read`; SharePoint
   `User.Read.All` — see the least-privilege note below; `AllSites.Read` is **not** required)
   **and grant admin consent** (mandatory because `User.Read.All` is admin-only — see Part 3):
   ```powershell
   az ad app permission admin-consent --id 490c4511-45ac-45d4-9847-61b6e45057b2
   ```

3. **Function — wire the OBO exchange.** `UserCredentialFactory` supports two paths; pick one:

   | | (A) Client-secret OBO — **deployed today** | (B) MI federated-credential OBO — **recommended target** |
   | --- | --- | --- |
   | Settings | `AZURE_TENANT_ID`, `OBO_CLIENT_ID`, `OBO_CLIENT_SECRET` | `WEBSITE_AUTH_CLIENT_ID`, `OVERRIDE_USE_MI_FIC_ASSERTION_CLIENTID`, `TokenExchangeAudience` |
   | Easy Auth | not required (token via `Authorization: Bearer`) | **required** (injects `X-MS-TOKEN-AAD-ACCESS-TOKEN`) |
   | Secret | yes (rotate/vault it) | **none** (MI federated identity credential) |
   | Wiring on app `490c4511…` | 3 secrets, 0 FICs → **this runs** | needs a **federated identity credential** trusting the MI |

   **To adopt (B):** enable Easy Auth on the Function App with app `490c4511…`; attach a user-assigned
   managed identity; add a **federated identity credential** on the OBO app whose subject is that MI and
   audience `api://AzureADTokenExchange`; set `WEBSITE_AUTH_CLIENT_ID` +
   `OVERRIDE_USE_MI_FIC_ASSERTION_CLIENTID`; delete `OBO_CLIENT_SECRET`. This removes the secret and the
   API-connections connector dependency and gives a CA-governable identity.

   > **Reality check (verified live):** `func-mcp-profile-27277` has `OBO_CLIENT_ID` + `OBO_CLIENT_SECRET`
   > set and Easy Auth **disabled**, and app `490c4511…` has **3 client secrets / 0 federated
   > credentials**. So path **(A)** is what currently runs.

   **Set the settings on the deployed Function App (path A):**
   ```powershell
   az functionapp config appsettings set -g rg-fdr -n func-mcp-profile-27277 --settings `
     AZURE_TENANT_ID=cbe03044-c23b-46df-93a5-c018d51915d8 `
     OBO_CLIENT_ID=490c4511-45ac-45d4-9847-61b6e45057b2 `
     REQUIRED_SCOPE=SharePoint.MCP.Read
   ```
   Keep the secret **out of plain settings** — store it in Key Vault and reference it (the Function's
   managed identity needs `get` on secrets):
   ```powershell
   az functionapp config appsettings set -g rg-fdr -n func-mcp-profile-27277 --settings `
     "OBO_CLIENT_SECRET=@Microsoft.KeyVault(SecretUri=https://<vault>.vault.azure.net/secrets/obo-client-secret/)"
   ```
   *(Path B removes `OBO_CLIENT_SECRET` entirely — see the (B) column above.)*

4. **Foundry — create the OAuth2 pass-through connection** `SharePointProfile`
   (**Management center → Connected resources → + New connection → Custom / OAuth2**, or
   `infra/core/ai/connection.bicep`). This connection performs the identity pass-through — it forwards
   the user's `SharePoint.MCP.Read` bearer to the MCP endpoint:

   | Field | Value |
   | --- | --- |
   | Name | `SharePointProfile` |
   | Auth type | **OAuth2** (RemoteTool / `GenericProtocol`) |
   | Target | `https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp` |
   | Scopes | `api://490c4511-…/SharePoint.MCP.Read` **and** `offline_access` (first char must be `a` — no leading whitespace) |
   | Credentials | clientId + clientSecret of app `490c4511` (**same app** is client *and* resource; shares the Function's `OBO_CLIENT_SECRET`) |
   | Authorize/Token/Refresh | `https://login.microsoftonline.com/<tenant>/oauth2/v2.0/{authorize,token,token}` |

   The full delete+recreate script (needed when the scope drifts) is in **Part 4**.

5. **Toolbox — register it and bind the connection.** The toolbox `SharePointToolBox` is declared in
   **`azure.yaml`** under `services.HostedSecureMcpAgent.config.toolboxes` and is created/updated by
   **`azd provision` / `azd up`** (the `azure.ai.agents` extension). Its single tool binds the
   connection by name:
   ```yaml
   toolboxes:
     - name: SharePointToolBox
       tools:
         - type: mcp
           project_connection_id: SharePointProfile
           server_url: https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp
           require_approval: never
   ```
   Alternatively manage it in the portal **Toolboxes** blade or via the toolboxes **data-plane API**
   (`{projectEndpoint}/toolboxes?api-version=v1`; set the default version with
   `PATCH {ep}/toolboxes/SharePointToolBox?api-version=v1` body `{"default_version":"N"}` — the current
   default is **version 3**, one `mcp` tool). The agent loads it with
   `AddFoundryToolboxes("SharePointToolBox")`. `toolbox-secure-mcp.yaml` is the standalone toolbox
   descriptor if you create it outside azd.

6. **Verify.** Ask the agent for the profile → complete consent #1 (sign-in link) → server does OBO →
   returns SharePoint/Graph data. If `sources` are all `false`, consent #2 (downstream) is missing →
   admin-consent (Step 2).

### Least-privilege: which downstream scopes do you actually need?

`get_sharepoint_profile` (in `ProfileTools.cs`) makes exactly two calls. Map each to its **minimum**
delegated scope — do not over-grant:

| Call | Resource | Fields returned | Min scope |
| --- | --- | --- | --- |
| `GET /me?$select=displayName,givenName,mail,userPrincipalName,jobTitle,country,usageLocation` | Graph | name, email, jobTitle, country | **`User.Read`** |
| `.../SP.UserProfiles.PeopleManager/GetMyProperties` | SharePoint UPS | PreferredName, SPS-JobTitle, **Responsibilities, PastProjects, Interests**, IntranetCountry | **`User.Read.All`** ("Read user profiles") |

- **`AllSites.Read` is NOT required for this use case — and has been removed.** It grants read on **site
  content** (lists/files). `GetMyProperties` reads the **User Profile Service** (gated by SharePoint
  `User.Read.All`), not site content. It was dropped from both the app registration and the consent grant;
  the effective SharePoint scope is now **`User.Read.All` only** (verified live).
- **`User.Read.All` is only needed for the SharePoint-only fields** (Responsibilities, PastProjects,
  Interests, SPS-JobTitle). It is **admin-consent-only**. SharePoint has **no** narrower "read my own
  profile" delegated scope, so you can't reduce it further while still calling UPS.
- **Biggest win — go Graph-only:** if you don't need the SharePoint-only arrays, drop the entire UPS call
  and keep just Graph **`User.Read`**. That removes *both* SharePoint scopes **and** the admin-consent
  prerequisite. `/me` already covers name/email/jobTitle/country.

| You need… | Grant | Admin consent? |
| --- | --- | --- |
| Basic profile only | Graph `User.Read` | **No** ✅ |
| + SharePoint UPS arrays | Graph `User.Read` + SharePoint `User.Read.All` (`AllSites.Read` removed) | Yes (`User.Read.All`) |

> **Applied + empirically verified (agent run):** `AllSites.Read` was removed in two places — (1) the API
> app's `requiredResourceAccess`, and (2) the SharePoint OAuth2 grant, PATCHed from
> `AllSites.Read User.Read.All` → `User.Read.All`. Removing the app-registration declaration alone is
> **not** sufficient; the existing `oauth2PermissionGrant` retains the old scope until PATCHed. No re-consent
> is needed to *shrink* a grant. **Confirmed via the agent playground:** with `User.Read.All` only,
> `get_sharepoint_profile` still returns the SharePoint-only UPS fields (Responsibilities, Past Projects,
> Interests) alongside Graph fields — proving `AllSites.Read` is not required for `GetMyProperties`.
>
> ```powershell
> az rest --method PATCH \
>   --url "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/<grantId>" \
>   --headers "Content-Type=application/json" --body '{ "scope": "User.Read.All" }'
> ```

### New-server checklist

- [ ] API app + `api://…/SharePoint.MCP.Read` **User** scope
- [ ] Downstream perms **scoped to what the code calls** (drop `AllSites.Read`; Graph-only if you don't need UPS arrays)
- [ ] Downstream perms **admin-consented** if `User.Read.All` is kept (admin-only)
- [ ] OBO path chosen: (A) secret in Key Vault, **or** (B) MI + federated credential + Easy Auth
- [ ] Function endpoint reachable, `host.json` `webhookAuthorizationLevel: Anonymous`
- [ ] Foundry `OAuth2 / RemoteTool` connection with correct scopes + endpoints
- [ ] Toolbox binds the connection; agent loads the toolbox
- [ ] `REQUIRED_SCOPE=SharePoint.MCP.Read` set; secret **not** in source control

---

## Part 1a — Governance demo: publish → Entra Agent ID

**Goal:** show that an *unpublished* agent runs under the **shared project identity**, while a
*published* hosted agent gets its own **Entra Agent ID** (Preview) that you can govern like a user.

> **Preview + licensing:** Microsoft Entra **Agent ID** is in **Preview** and is part of **Microsoft
> Agent 365** (Frontier program). Whether publishing surfaces a governable agent identity in *your*
> tenant depends on that entitlement. Capture the actual after-state (below) to confirm.

### Capture the "before" (already done)
Baseline snapshot: `session files → state-before-publish/SNAPSHOT.md`. Key point: **no
`HostedSecureMcpAgent` agent identity exists yet**; all access is via the connection's `AllPrincipals`
grants under the shared project identity.

### Publish
Use one of:
- **Foundry portal** → the agent → **Publish**, or
- **azd**: `azd up`, or the Toolbox remote-build publish (`agent.yaml` has
  `dependency_resolution: remote_build`).

### Captured "after" (this repo, verified live)
Publishing produced **two** first-class identities (full dump: session
`state-after-publish/SNAPSHOT.md`):

| Identity | Graph type | id |
| --- | --- | --- |
| **Agent ID** `…HostedSecureMcpAgent-AgentIdentity` | **`#microsoft.graph.agentIdentity`** (spType `ServiceIdentity`) | `f1b61956-f69a-4c7b-a15e-d9a32dbff66f` |
| **Blueprint** `…-AgentIdentityBlueprint` | **`#microsoft.graph.agentIdentityBlueprintPrincipal`** (spType `Application`) | obj `495f5022-0e16-48cf-98f9-19fe211d7cf1` |

- **Owners / sponsors:** `gbelenky` (user) **+** the project SP `rsc-fdr-swc/projects/prj-fdr-swc` — so
  owner/sponsor governance is populated automatically.
- **accountEnabled:** `true`; tags carry `projectId` + `virtualWorkspaceId` (matches the connector).
- **Direct access grants on the Agent ID:** `oauth2PermissionGrants` = **empty**,
  `appRoleAssignments` = **empty**.

Reproduce the capture:
```powershell
$out = "<session>\files\state-after-publish"; New-Item -ItemType Directory -Force $out | Out-Null
$agent = "f1b61956-f69a-4c7b-a15e-d9a32dbff66f"
az rest --method GET --uri "https://graph.microsoft.com/v1.0/servicePrincipals/$agent`?`$select=id,appId,displayName,accountEnabled,servicePrincipalType,tags" -o json | Tee-Object "$out\agent-identity.json"
az rest --method GET --uri "https://graph.microsoft.com/v1.0/servicePrincipals/$agent/owners" -o json | Tee-Object "$out\agent-owners.json"
az rest --method GET --uri "https://graph.microsoft.com/v1.0/servicePrincipals/$agent/oauth2PermissionGrants" -o json | Tee-Object "$out\agent-oauth2grants.json"
```

> **Key finding (drives Part 2):** the Agent ID has **no direct grants** — the MCP call path is *still*
> the **connection pass-through** (user token + the API app's `AllPrincipals` grants). Publishing created
> the governable identity but did **not** move the call path onto it. So "revoke via Agent ID" means
> **disable the Agent ID** or **Conditional Access on it**, not "delete its grant" (there is none yet).

### What governance you gain (per Microsoft Learn)
- **Conditional Access for agents** — adaptive, risk-based access to the MCP server API resource.
- **ID Governance** — lifecycle via entitlement-management **access packages**, owners/sponsors, expiry.
- **Individual / blueprint / tenant-wide** disable controls (see Part 2).

---

## Part 2 — Revoke the agent's access after publishing

Two very different levers — pick based on blast radius:

### A. Governed revoke — via the **Agent ID** (recommended, precise)
Once published, revoke *this agent's* access without touching anyone else's. Microsoft Entra Agent ID
(Preview) supports three scopes:

| Scope | Effect | Where |
| --- | --- | --- |
| **Individual agent** | Disable the agent identity → blocks its token issuance, so it can no longer call the MCP server | Entra admin center → **Agents** (admin); **My Account → Manage agents** (owner/sponsor) |
| **Blueprint** | Disable the blueprint → blocks new identities from it and existing ones | Entra admin center → agent **blueprint** page |
| **Tenant-wide** | **Conditional Access** policy blocking agent authentication | Entra → Conditional Access (target agent identities) |

Precise CLI equivalent of the individual-agent disable (block token issuance) — using the **real** Agent
ID captured after publish:
```powershell
# Disable the published agent identity (reversible — set true to restore)
# f1b61956… = #microsoft.graph.agentIdentity for HostedSecureMcpAgent
az ad sp update --id f1b61956-f69a-4c7b-a15e-d9a32dbff66f --set accountEnabled=false
```
Or scope it with **Conditional Access** targeting the agent identity → *Block* access to the
`Secure MCP Demo API` (`490c4511…`) resource — this revokes access to the MCP server specifically while
leaving the agent able to do everything else. Re-enabling restores access.

> **Important nuance (verified live):** right after publish the Agent ID has **no direct grants** — the
> MCP call path is *still* the connection pass-through (user token). So:
> - **Disable the Agent ID** stops the agent from running at all → indirectly cuts MCP access (blunt-ish,
>   but scoped to *this agent*, and reversible).
> - **Conditional Access on the Agent ID** for resource `490c4511…` is the *surgical* "revoke MCP access
>   only" lever.
> - To make deleting a **grant** the revoke lever, first move the connection to **`AgenticIdentity`**
>   auth so the Agent ID (not the user token) is the MCP caller — then remove its app-role/grant.

> This is the demo the user wants: **publish → the agent has its own Agent ID → disable/CA-block that
> identity → the agent loses access to the MCP server, nothing else breaks.**

### B. Blunt revoke — delete the tenant-wide grant (affects everyone)
Deleting the connection's `AllPrincipals` grant kills the connection for **all** users (local, Playground,
every agent) and there's no interactive link to re-consent from a hosted agent — you'll have to
`admin-consent` again. Use only to demonstrate the *wrong/heavy* lever:
```powershell
# Connection sign-in grant (breaks consent #1 for everyone):
az rest --method DELETE --uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/eAUNOEPX-0WcRFdRdvBe5FPdMhJ4_N5Kkgp2zd7Qww0"
# Downstream OBO grants (breaks the OBO exchange for everyone):
az rest --method DELETE --uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/U90yEnj83kqSCnbN3tDDDXxyKOrcgL1CiWXI76DNjU8"
az rest --method DELETE --uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/U90yEnj83kqSCnbN3tDDDX0U4evuRTdPtOUMZh5J9Xk"
```
To restore: `az ad app permission admin-consent --id 490c4511…` (recreates downstream) and re-authorize
the connection.

**Contrast to make on stage:** A revokes *one governed identity* (Agent ID) surgically and reversibly;
B is a tenant-wide sledgehammer with no clean re-consent path for hosted agents. Publishing + Agent ID
is exactly what turns "revoke" from B into A.

---

## Troubleshooting

### Agent narrates "Calling the tool…" but no profile and **no consent card** — MCP server unreachable (`tools/list` timeout)

**Symptom.** In the Playground the agent replies with a plain message such as *"Calling the tool to get your
SharePoint profile now."* then stops — no profile data, and **no sign-in / consent card ever appears**.

**Why the consent card is missing (important).** The connection sign-in card is emitted by the **Foundry
platform / Toolbox**, not by the MCP server (see *Part 3*). The platform only emits it once the Toolbox can
**enumerate the server's tools**. If `tools/list` fails, the agent receives **zero tools**, so the model
narrates an intention to call a tool that isn't there — and there is nothing for the platform to request
consent *for*. So "no consent card" is a **downstream symptom of an unreachable MCP server**, not a consent bug.

**Diagnosis (top-down, follow the telemetry).**
```powershell
# 1) Foundry PROJECT App Insights — did tools/list fail?
az monitor app-insights query --app prj-fdr-swc-appinsights-HRAgent -g rg-fdr `
  --analytics-query "exceptions | where timestamp > ago(3h) | where outerMessage has 'tools/list' or outerMessage has 'Initialization timed out' | project timestamp, outerMessage | order by timestamp desc" -o table
# Look for: 'tools/list failed for SharePointProfile … Initialization timed out'

# 2) Is the Function host even up? (503 or timeout == host not starting)
Invoke-WebRequest "https://func-mcp-profile-27277.azurewebsites.net" -TimeoutSec 30 -UseBasicParsing

# 3) FUNCTION App Insights — any telemetry at all? Zero rows == host never started.
az monitor app-insights query --app appi-func-mcp-profile-27277 -g rg-fdr `
  --analytics-query "union requests, traces | where timestamp > ago(24h) | summarize count()" -o table
```

**Root cause (this tenant).** The Function runs on **Flex Consumption (FC1)**, which *requires* a reachable
storage account for both its deployment package **and** `AzureWebJobsStorage`. The MCAPS **SFI** policy
initiative `MCAPSGovDeployPolicies` — definition *"SFI - Disable public network access on Storage accounts
(excluding NSP configured resources)"*, effect **`modify`**, assigned at the tenant management group — forces
`publicNetworkAccess: Disabled` on **every write** to the storage account. With **no private endpoint** and
**no VNet integration**, the Flex Consumption host can't reach its own storage → host never starts → base URL
503/timeout → `tools/list` times out → agent gets 0 tools.

> Toggling `--public-network-access Enabled` does **not** stick: the activity log shows a
> `Microsoft.Authorization/policies/modify/action` firing on the same write that re-Disables it. Do not fight
> the policy — make the storage reachable **privately** instead.

**Compliant fix — private endpoints + Flex Consumption VNet integration** (applied to this repo's deployment):
```powershell
$RG="rg-fdr"; $FUNC="func-mcp-profile-27277"; $ST="stmcpprofile27277"; $LOC="swedencentral"
$STID=$(az storage account show -n $ST -g $RG --query id -o tsv)

# 1) VNet + two subnets: one for private endpoints, one delegated for Flex Consumption egress
az network vnet create -g $RG -n vnet-mcp-profile -l $LOC --address-prefixes 10.30.0.0/16
az network vnet subnet create -g $RG --vnet-name vnet-mcp-profile -n snet-pe   --address-prefixes 10.30.1.0/24
az network vnet subnet create -g $RG --vnet-name vnet-mcp-profile -n snet-func --address-prefixes 10.30.2.0/24 `
  --delegations Microsoft.App/environments

# 2) Private DNS zones (blob/queue/table) + VNet links
foreach ($z in "blob","queue","table") {
  az network private-dns zone create -g $RG -n "privatelink.$z.core.windows.net"
  az network private-dns link vnet create -g $RG -z "privatelink.$z.core.windows.net" -n "link-$z" `
    --virtual-network vnet-mcp-profile --registration-enabled false
}

# 3) Private endpoints for blob/queue/table + DNS zone groups
foreach ($z in "blob","queue","table") {
  az network private-endpoint create -g $RG -n "pe-stmcp-$z" -l $LOC `
    --vnet-name vnet-mcp-profile --subnet snet-pe `
    --private-connection-resource-id $STID --group-id $z --connection-name "conn-$z"
  az network private-endpoint dns-zone-group create -g $RG --endpoint-name "pe-stmcp-$z" `
    -n "zg-$z" --private-dns-zone "privatelink.$z.core.windows.net" --zone-name $z
}

# 4) Enable the Function's outbound VNet integration, then restart
az functionapp vnet-integration add -g $RG -n $FUNC --vnet vnet-mcp-profile --subnet snet-func
az functionapp restart -g $RG -n $FUNC
```
Storage stays `publicNetworkAccess: Disabled` (SFI-compliant) but is now reachable over the private endpoints.

**Verify the fix** (all three must pass):
```powershell
# a) host is up
Invoke-WebRequest "https://func-mcp-profile-27277.azurewebsites.net" -TimeoutSec 30 -UseBasicParsing   # expect 200

# b) tools/list returns the tools (this is exactly what the Toolbox does)
$key = az functionapp keys list -g rg-fdr -n func-mcp-profile-27277 --query "systemKeys.mcp_extension" -o tsv
Invoke-WebRequest "https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp?code=$key" `
  -Method Post -ContentType "application/json" -Headers @{Accept="application/json, text/event-stream"} `
  -Body '{"jsonrpc":"2.0","id":1,"method":"tools/list","params":{}}' -TimeoutSec 30 -UseBasicParsing
# expect 200 with get_secure_status + get_sharepoint_profile

# c) private endpoints Approved
foreach ($g in "blob","queue","table") { az network private-endpoint show -g rg-fdr -n "pe-stmcp-$g" `
  --query "privateLinkServiceConnections[0].privateLinkServiceConnectionState.status" -o tsv }
```
Then in the Playground ask *"get my SharePoint profile"* → the **real** connection sign-in card appears
(consent #1), and after sign-in the profile renders.

### Sign-in "succeeds" but the profile never returns (looping consent) — `AADSTS65005` at token exchange

**Symptom.** In the Playground the consent window shows *"Authentication successful"*, but the tool never
returns data and immediately re-prompts sign-in (a loop). The final `.../nextgen/closeMe?error=…` popup
carries the real error **base64-encoded** in the `error` query parameter.

**Step 1 — decode the error.** Copy the value of the `error=` query-string parameter from the `closeMe`
URL and decode it (PowerShell):
```powershell
# Paste ONLY the value of the ?error= parameter (URL-decode %3d -> = first if present):
$err = "<paste base64 from closeMe URL>"
[System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($err))
```
For this bug it decodes to:
```
error=invalid_client
error_description=AADSTS65005: The application '490c4511-45ac-45d4-9847-61b6e45057b2'
asked for scope 'SharePoint.MCP.Read' that doesn't exist.
```
The tell-tale sign is that the scope in the error is the **bare** `SharePoint.MCP.Read` — the
`api://490c4511-…/` **resource prefix is missing**, even though the `/authorize` request (visible in the
sign-in URL) sent the full `api://490c4511-…/SharePoint.MCP.Read`.

**Root cause.** A stray **leading whitespace character (TAB `\t` or space)** got into the connection's
**Scopes** field — typically by pasting the value from a formatted table/doc cell. The stored scope was:
```
"\tapi://490c4511-45ac-45d4-9847-61b6e45057b2/SharePoint.MCP.Read"
```
The `/authorize` leg trims the leading whitespace (so sign-in succeeds), but the `/token` leg sends the
**raw** stored value. Entra cannot match `\tapi://…` to any registered scope, so it falls back to the
default resource (**Microsoft Graph**), which has no `SharePoint.MCP.Read`, and returns **AADSTS65005**
(surfaced as `invalid_client`). That failed token exchange is why the tool loops.

#### Environment values (this deployment)
Substitute your own where noted; the concrete values below are for the `HostedSecureMcpAgent` demo.

| Placeholder | Value |
|-------------|-------|
| Subscription | `b651dacd-e6f5-465b-a17c-25f3a2cdd0c8` |
| Resource group | `rg-fdr` |
| Foundry account | `rsc-fdr-swc` |
| Foundry project | `prj-fdr-swc` |
| Connection name | `SharePointProfile` |
| Tenant ID | `cbe03044-c23b-46df-93a5-c018d51915d8` |
| App / client ID (client **and** resource) | `490c4511-45ac-45d4-9847-61b6e45057b2` |
| Exposed scope | `api://490c4511-45ac-45d4-9847-61b6e45057b2/SharePoint.MCP.Read` |
| MCP target | `https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp` |
| ARM API version | `2025-04-01-preview` |
| Client secret | **Do not hardcode** — read from your secure store (see Step 4) |

**Step 2 — detect the bad scope.** Read the connection's stored scopes and print the numeric code of the
first character of each. A leading TAB is `9`, a leading space is `32`; a healthy scope starts with `a`
(`97`):
```powershell
$sub="b651dacd-e6f5-465b-a17c-25f3a2cdd0c8"; $rg="rg-fdr"
$acct="rsc-fdr-swc"; $proj="prj-fdr-swc"; $conn="SharePointProfile"; $api="2025-04-01-preview"
$url="https://management.azure.com/subscriptions/$sub/resourceGroups/$rg/providers/Microsoft.CognitiveServices/accounts/$acct/projects/$proj/connections/$conn?api-version=$api"

$r = az rest --method get --url $url | ConvertFrom-Json
$r.properties.scopes | ForEach-Object { "firstCharCode={0}  value=[{1}]" -f ([int][char]$_[0]), $_ }
# 9  or 32  => corrupted (leading tab / space)  -> apply the fix
# 97 ('a')  => healthy
```

> **Why an in-place edit is NOT enough.** The scope is baked into the **APIM OAuth credential provider**
> (the `https://global.consent.azure-apim.net/redirect/<id>` behind the connection) at the moment the
> connection is **first created**. Editing the connection *record* afterwards does **not** rewrite that
> provider:
> - `PATCH` returns HTTP 200 but merges and keeps the corrupted scope.
> - `PUT` updates the record's `scopes` (a later `GET` looks clean, `firstCharCode=97`) **but reuses the
>   same `redirectUrl`** — the live provider still holds the tabbed scope, so the `/token` leg keeps
>   failing with the identical AADSTS65005.
>
> The corruption only clears when the provider is **re-minted**, which happens on **delete + recreate**
> (the new connection gets a **new** `redirect/<id>`).

**Step 3 — delete the connection.**
```powershell
az rest --method delete --url $url
```

**Step 4 — recreate it with a clean scope.** The `OAuth2` auth type requires `credentials`
(`clientId` + `clientSecret`); pull the secret from your secure store (here, the Function App's
`OBO_CLIENT_SECRET`, so the connection and the OBO server share the exact same secret):
```powershell
$rg="rg-fdr"; $tenant="cbe03044-c23b-46df-93a5-c018d51915d8"
$clientId="490c4511-45ac-45d4-9847-61b6e45057b2"
$scope="api://$clientId/SharePoint.MCP.Read"     # first char MUST be 'a' — no leading whitespace

$clientSecret = az functionapp config appsettings list -g $rg -n func-mcp-profile-27277 `
  --query "[?name=='OBO_CLIENT_SECRET'].value | [0]" -o tsv
# (or: $clientSecret = az keyvault secret show --vault-name <kv> --name <name> --query value -o tsv)

$body = @{ properties = @{
  authType         = "OAuth2"
  category         = "RemoteTool"
  group            = "GenericProtocol"
  target           = "https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp"
  authorizationUrl = "https://login.microsoftonline.com/$tenant/oauth2/v2.0/authorize"
  tokenUrl         = "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
  refreshUrl       = "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
  scopes           = @($scope, "offline_access")
  metadata         = @{ oAuthProvider = "custom"; type = "custom_MCP" }
  credentials      = @{ clientId = $clientId; clientSecret = $clientSecret }
}} | ConvertTo-Json -Depth 6

# az rest on Windows can't take inline JSON reliably — write to a temp file and pass with @:
$tmp = New-TemporaryFile; $body | Set-Content -Path $tmp -Encoding utf8
$resp = az rest --method put --url $url --headers "Content-Type=application/json" --body "@$tmp" | ConvertFrom-Json
Remove-Item $tmp -Force
"NEW redirectUrl : $($resp.properties.redirectUrl)"   # <-- note this new redirect id
$resp.properties.scopes | ForEach-Object { "firstCharCode={0}  [{1}]" -f ([int][char]$_[0]), $_ }
```

**Step 5 — register the NEW redirect on the app registration.** The recreated connection minted a new
`redirect/<id>`; the app only trusts the old ones, so add the new one (keep the existing entries):
```powershell
$appObj="4ca01356-c824-4255-8855-262ab02f122f"   # object id of app 490c4511
$new = $resp.properties.redirectUrl              # from Step 4
$app = az rest --method get --url "https://graph.microsoft.com/v1.0/applications/$appObj" | ConvertFrom-Json
$updated = @($app.web.redirectUris) + $new | Select-Object -Unique
$b = @{ web = @{ redirectUris = $updated } } | ConvertTo-Json -Depth 5
$tmp = New-TemporaryFile; $b | Set-Content $tmp -Encoding utf8
az rest --method patch --url "https://graph.microsoft.com/v1.0/applications/$appObj" `
  --headers "Content-Type=application/json" --body "@$tmp"; Remove-Item $tmp
```

**Step 6 — verify + re-test.** Confirm the recreated connection's scope is clean (`firstCharCode=97`) and
the app now lists the new redirect, then re-run **`get my SharePoint profile`** in the Playground. If the
old sign-in still loops from a cached bad token, disconnect/reconnect the connection once in the Playground
to force a fresh sign-in.

> **Prevention.** When filling the **Scopes** field in the connection UI, type it by hand or paste from a
> plain-text editor — never from a formatted table/doc cell, which can carry a leading TAB. Confirm the
> value begins with `a` (`api://…`) **before** saving, because the value is baked into the credential
> provider at create time.

**Related dead ends (ruled out during debugging — don't chase these).** The exposed scope genuinely
exists on both the app registration and its service principal; the client secret is valid; and tenant
policy permits user consent. Registering the connection's **existing** redirect on the app did **not**
help either — because that provider had already baked in the corrupted scope; only a re-minted provider
(delete + recreate) fixes it. Also note that because the OAuth **client and the protected resource are the
same app** (`490c4511`), Entra issues the token **without** creating an `oauth2PermissionGrant` and usually
shows an **empty consent window** — that is expected behavior for a self-referential scope, **not** the bug.

### Consent succeeds but the agent replies "Authorization is required" and no profile renders — `McpProtocolException` (empty tool arguments)

**Symptom.** Sign-in completes ("Sign in successful"), but the agent answers with an *"Authorization is
required for SharePointProfile…"* fallback and the profile never appears. The **Function's** Application
Insights shows **no `tools/call`** during the test (only deploy-time `initialize`/`tools/list`), which makes
it look like an auth problem — it is not.

**Where the real error lives.** Agent/orchestration traces go to the **project** tracing App Insights
(`prj-fdr-swc-appinsights-HRAgent`), **not** the Function's. The failing span is:
```
dependencies | where name == "execute_tool call_tool"
→ customDimensions["error.type"] = ModelContextProtocol.McpProtocolException
```
There is no matching row in the `exceptions` table — the error is carried only on the span's `error.type`.

**Root cause.** The MCP tools originally took **no parameters**. When gpt-4o invokes them through the
Foundry toolbox's generic `call_tool` meta-tool it sends **empty arguments** (`{}`). A parameterless /
empty-schema function makes the Responses API reject the call (`HTTP 400 invalid_request_error:
missing_required_parameter: input`); once a **required** `input` property is added, the Functions MCP
extension instead rejects empty args at the protocol layer with
`-32602 "One or more required tool properties are missing values. Please provide: input"` — surfaced to the
agent as `McpProtocolException`. **Either way the call never reaches your function code**, so the Function's
App Insights stays silent and the model emits its "authorization required" fallback. This is **not** an
auth, scope, or consent failure.

**Fix — expose one *optional* argument (do not make it required).** Give each tool a single `input`
property that your code ignores, marked **optional** so empty args are accepted and still reach your code:
```csharp
[McpToolProperty("input", "Optional free-text request; value is not used and may be omitted.", false)]
    string? input = null
```
- **Optional** (`isRequired: false`) keeps the schema non-empty (avoids the Responses API 400) **and**
  accepts `{}` (avoids the `-32602` protocol error). Both `{}` and `{"input":"…"}` now reach your function.
- **Required** (`isRequired: true`) is the wrong setting: it hard-fails with `-32602` whenever the model
  sends `{}`, reproducing the exact `McpProtocolException`.

> **Attribute signature (isolated worker).** `Microsoft.Azure.Functions.Worker.Extensions.Mcp` uses
> `McpToolPropertyAttribute(string propertyName, string description, bool isRequired = false)` — **three
> args, no property-type string**. (The in-process extension has a different 4-arg
> `(name, type, description, isRequired)` overload; passing a type string to the Worker attribute yields
> `CS1503: cannot convert from 'string' to 'bool'`.)

**Verify the fix directly against the Function (no agent needed).** Drive the MCP endpoint over Streamable
HTTP with a real user token minted by the Azure CLI — the CLI client is pre-authorized on the resource app
and pre-authorization is keyed by the stable **scope ID**, so it survives scope renames:
```powershell
# 1) mint a delegated user token for the resource scope
$scope = "api://490c4511-45ac-45d4-9847-61b6e45057b2/SharePoint.MCP.Read"
$bearer = az account get-access-token --scope $scope --query accessToken -o tsv
# 2) system key for the MCP extension endpoint
$key = az functionapp keys list -g rg-fdr -n func-mcp-profile-27277 `
  --query "systemKeys.mcp_extension" -o tsv
```
Then POST `initialize` → `notifications/initialized` → `tools/call` (with header `Authorization: Bearer
<token>` and `Accept: application/json, text/event-stream`) to
`https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp?code=<key>`. A healthy
`get_sharepoint_profile` returns the full profile with `"sources": { "sharePointUserProfile": true,
"graphMe": true }` — confirming the schema gate, the OBO exchange, and **both** downstream Graph + SharePoint
calls in one shot, independent of the agent runtime.

> **`sharePointUserProfile: false` but `graphMe: true`?** The Graph half of OBO works but the SharePoint
> UPS call is missing its delegated grant. The resource app's service principal needs
> **`User.Read.All`** granted for **Office 365 SharePoint Online**
> (`00000003-0000-0ff1-ce00-000000000000`) and **admin-consented** (it's admin-only). `AllSites.Read` is
> **not** required (see the least-privilege section — `GetMyProperties` reads the User Profile Service,
> not site content). The code degrades gracefully and still returns the Graph fields.

### After a scope **rename**: tool call fails ~200 ms with `McpProtocolException`, **no Function activity, no sign-in log**

**Symptom.** Everything worked, then you renamed the resource app's delegated scope (e.g.
`MCP.Access` → `SharePoint.MCP.Read`). Now the Playground replies *"Authorization is required for
SharePointProfile"* and no profile renders. Distinguishing evidence:
- Project tracing AI: `execute_tool call_tool` → `error.type = McpProtocolException`, ~200 ms, `success=False`.
- Function App Insights (`appi-func-mcp-profile-27277`): **only** `initialize` + `tools/list` (toolbox
  discovery) around the attempt — **no `get_sharepoint_profile` execution, no 401**.
- Entra **sign-in logs** for the connection's OAuth client app: **no token/refresh attempt** at call time
  (only the one interactive authorize right after the connection was created).

This triad means **Foundry aborts at the connection's token step, before it ever opens the MCP HTTP call** —
so it is *not* the empty-args bug above (that one reaches the protocol layer). It is the **Foundry `OAuth2`
connection's cached authorization gone stale / its stored scope drifting off the baseline** during the
rename churn.

**Two things to check on the connection** (Foundry project `prj-fdr-swc`, connection `SharePointProfile`):
```powershell
$sub="b651dacd-e6f5-465b-a17c-25f3a2cdd0c8"; $rg="rg-fdr"; $acc="rsc-fdr-swc"; $proj="prj-fdr-swc"
$api="2025-04-01-preview"
az rest --method get --url "https://management.azure.com/subscriptions/$sub/resourceGroups/$rg/providers/Microsoft.CognitiveServices/accounts/$acc/projects/$proj/connections/SharePointProfile?api-version=$api" `
  --query "properties.{authType:authType,scopes:scopes,error:error}" -o json
```
1. **`scopes` must use the `api://` form** — `api://490c4511-…/SharePoint.MCP.Read` (plus `offline_access`),
   matching the resource app's `identifierUri`. A bare-GUID scope (`490c4511-…/SharePoint.MCP.Read`) is the
   drifted value seen on broken connections; align it back to the baseline `api://` form.
2. **`error` must be `null`.**

**Fix — PUT the connection back to the baseline scope and force a clean re-authorization.** `PATCH` returns
`200` but **cannot change `scopes`** (silent no-op); you must `PUT`, and a `PUT` requires a **non-empty
`credentials` object**. If you don't have the client secret, rotate it first (Microsoft CLI only):
```powershell
# rotate the connection's OAuth client secret (client = resource app 490c4511 — same app is client and API)
$sec = az ad app credential reset --id 490c4511-45ac-45d4-9847-61b6e45057b2 `
  --display-name foundry-conn --years 2 --query password -o tsv
# body: preserve connectorName + redirectUrl so the APIM connector linkage survives
@{ properties = @{ category="RemoteTool"; authType="OAuth2"; target="https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp";
   credentials=@{ clientId="490c4511-45ac-45d4-9847-61b6e45057b2"; clientSecret=$sec };
   metadata=@{ connectorName="4360553e-19af-42aa-acfa-2559a227cd21-SharePointProfile";
     redirectUrl="https://global.consent.azure-apim.net/redirect/4967e7bfcd084f8c8ea69806cb60c68b" };
   scopes=@("api://490c4511-45ac-45d4-9847-61b6e45057b2/SharePoint.MCP.Read","offline_access") } } |
  ConvertTo-Json -Depth 6 | Out-File tmp_put.json -Encoding ascii
az rest --method put --url "https://management.azure.com/subscriptions/$sub/resourceGroups/$rg/providers/Microsoft.CognitiveServices/accounts/$acc/projects/$proj/connections/SharePointProfile?api-version=$api" --body "@tmp_put.json"
Remove-Item tmp_put.json   # contains the live secret — delete immediately
```
The scope PUT + secret rotation **invalidates the connector's cached token**, which is the point: it forces a
**one-time interactive re-authorize** on the next Playground attempt. Because tenant-wide **admin consent**
(`AllPrincipals`, scope `SharePoint.MCP.Read offline_access`) already exists, that authorize is **silent** —
no per-user consent screen.

**Final step (must be done in the Playground — cannot be automated).** Send *"get my sharepoint profile"*
once; if an **Authorize** prompt for `SharePointProfile` appears, complete it (it auto-closes). The connector
caches a fresh token, forwards it to the Function, OBO runs, and the profile renders. The interactive
authorize leg is a browser redirect and **cannot be completed headlessly** — it is the only part of this flow
that requires a human.

> **Why the scope format alone doesn't reject at AAD.** `az account get-access-token` succeeds for *both*
> `api://…/SharePoint.MCP.Read` and the bare-GUID form, so AAD tolerates both for a pre-authorized client.
> The real fault is the **connector's stale authorization** after the rename; re-aligning the scope to the
> baseline and rotating the secret is what triggers the clean re-auth that fixes it. Verify the Function
> itself is healthy independently with the CLI-token probe above **before** touching the connection.

---

## Part 3 — Do you need admin consent at the app registration?

**Short answer:** admin consent is a **hard prerequisite only because of the SharePoint `User.Read.All`
downstream scope**, which is admin-consent-only. Everything else is user-consentable. If you drop the
SharePoint UPS call and go **Graph-only (`User.Read`)**, you need **no admin consent at all**.

### The three consents on this app registration (live-verified)

`az rest GET /v1.0/oauth2PermissionGrants?$filter=clientId eq '<SP of 490c4511>'` currently returns
**three `AllPrincipals` grants**:

| Grant (client = app `490c4511` SP) | Resource | Admin-only? | Why it's granted |
| --- | --- | --- | --- |
| `SharePoint.MCP.Read` (self / connection sign-in) | app `490c4511` itself | No (type **User**) | Pre-consents the **connection sign-in** so users get a silent sign-in link instead of an approval screen |
| Graph `User.Read` | Microsoft Graph | No | Downstream OBO for `/me` |
| SharePoint `User.Read.All` | Office 365 SharePoint Online | **Yes** | Downstream OBO for the User Profile Service (`GetMyProperties`) |

### What admin consent does — and does NOT — do

- ✅ **Removes the downstream-OBO consent (#2).** Without admin consent, the OBO exchange for
  `User.Read.All` fails with `AADSTS65001` and the profile returns empty. `User.Read.All` **cannot** be
  user-consented, so for the full SharePoint profile **admin consent is mandatory**.
- ✅ **Suppresses the per-user *approval screen* on the connection sign-in (#1).** With the
  `SharePoint.MCP.Read` `AllPrincipals` grant in place, the first-use sign-in **auto-completes** ("Sign
  in successful") instead of showing permission checkboxes.
- ❌ **Does NOT remove the sign-in *link* itself.** The connection is an APIM OAuth2 connector that must
  run a **per-user authorization-code flow once** to mint that user's access+refresh token. That link
  **always surfaces in the chat on first use** (and after the refresh token expires or is revoked),
  regardless of admin consent. `require_approval: never` does not suppress it either. **This is consent
  #1 and it is unavoidable per user.**

| You need… | Downstream grant | Admin consent required? | First-use chat sign-in link |
| --- | --- | --- | --- |
| Basic profile only (Graph `/me`) | Graph `User.Read` | **No** ✅ | Yes (always) |
| + SharePoint UPS arrays | Graph `User.Read` + SharePoint `User.Read.All` | **Yes** (User.Read.All is admin-only) | Yes (always) |

Grant admin consent tenant-wide:
```powershell
az ad app permission admin-consent --id 490c4511-45ac-45d4-9847-61b6e45057b2
```

---

## Part 4 — Reset the connection and trigger a fresh user-consent / sign-in window

Use this when you need the **connection sign-in link to reappear** — for a clean demo of consent #1, or
after a scope change, a looping/stale token, or to onboard a user who never authorized. There are two
levers, from lightest to heaviest.

> These reset **consent #1 (the per-user connection sign-in)** only. They do **not** touch the
> downstream admin consent (#2) — that stays granted `AllPrincipals`, so the re-authorize is **silent**
> (a link that auto-completes), not a permission-approval prompt.

### Lever 1 — Per-user re-authorize in the Playground (lightest; affects only you)

Force *your own* connection token to be re-minted without touching anyone else:

1. Foundry **Playground** → the agent → open the **connection / tools** panel for `SharePointProfile`.
2. **Disconnect** (or "Sign out" / "Reconnect") the connection.
3. Send *"get my sharepoint profile"* again → the **"Sign in to SharePointProfile → Open consent"**
   link reappears in the chat → click it → *"Sign in successful"*.
4. Because that turn is consumed by the sign-in, **re-enter the query** (or let a programmatic client
   replay the original `input`). The profile then renders.

This is the everyday "make the consent window show up again" path and is the one to use on stage.

### Lever 2 — Delete + recreate the connection (heaviest; re-mints the APIM provider for everyone)

Do this when the sign-in **loops** or the stored scope is corrupted/drifted (see Troubleshooting) —
editing in place is **not** enough because the scope is baked into the APIM credential provider at
create time; only delete+recreate re-mints it (new `redirect/<id>`).

```powershell
$sub="b651dacd-e6f5-465b-a17c-25f3a2cdd0c8"; $rg="rg-fdr"
$acct="rsc-fdr-swc"; $proj="prj-fdr-swc"; $conn="SharePointProfile"; $api="2025-04-01-preview"
$url="https://management.azure.com/subscriptions/$sub/resourceGroups/$rg/providers/Microsoft.CognitiveServices/accounts/$acct/projects/$proj/connections/$conn?api-version=$api"

# 1) delete the connection (drops the stale APIM provider + everyone's cached connection token)
az rest --method delete --url $url

# 2) recreate with a clean scope (client = the SAME app 490c4511; secret shared with the Function's OBO)
$tenant="cbe03044-c23b-46df-93a5-c018d51915d8"
$clientId="490c4511-45ac-45d4-9847-61b6e45057b2"
$scope="api://$clientId/SharePoint.MCP.Read"     # first char MUST be 'a' — no leading whitespace
$clientSecret = az functionapp config appsettings list -g $rg -n func-mcp-profile-27277 `
  --query "[?name=='OBO_CLIENT_SECRET'].value | [0]" -o tsv

$body = @{ properties = @{
  authType="OAuth2"; category="RemoteTool"; group="GenericProtocol"
  target="https://func-mcp-profile-27277.azurewebsites.net/runtime/webhooks/mcp"
  authorizationUrl="https://login.microsoftonline.com/$tenant/oauth2/v2.0/authorize"
  tokenUrl="https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
  refreshUrl="https://login.microsoftonline.com/$tenant/oauth2/v2.0/token"
  scopes=@($scope,"offline_access")
  metadata=@{ oAuthProvider="custom"; type="custom_MCP" }
  credentials=@{ clientId=$clientId; clientSecret=$clientSecret }
}} | ConvertTo-Json -Depth 6
$tmp=New-TemporaryFile; $body | Set-Content $tmp -Encoding utf8
$resp = az rest --method put --url $url --headers "Content-Type=application/json" --body "@$tmp" | ConvertFrom-Json
Remove-Item $tmp -Force
"NEW redirectUrl : $($resp.properties.redirectUrl)"
```

Then **register the new `redirect/<id>` on the app** (see Troubleshooting Step 5 — the recreated
connection mints a new redirect the app must trust), and finally send *"get my sharepoint profile"* once
in the Playground to complete the fresh interactive sign-in. The interactive authorize leg is a browser
redirect and **cannot be completed headlessly** — it is the only human-in-the-loop step.

### Revoke a user's stored consent entirely (so the *approval* screen — not just the link — returns)

If you want the full permission-approval screen back (not the silent link), remove the `AllPrincipals`
grant for the connection scope **and** the user's own grant, then have the user re-authorize:
```powershell
# find and delete the SharePoint.MCP.Read grant(s); user re-consents on next sign-in
az rest --method GET --uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=clientId eq '<SP of 490c4511>'" `
  --query "value[?scope=='SharePoint.MCP.Read'].id" -o tsv
# az rest --method DELETE --uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/<id>"
```
> Deleting the `AllPrincipals` grant affects **all** users of the connection. Prefer Lever 1 for a
> single-user demo; use this only to demonstrate the full first-run approval experience.

### Prerequisites for any re-consent to succeed
- The signed-in user's Entra tenant **must equal** the project tenant (cross-tenant passthrough is unsupported).
- The user needs at least **Foundry Agent Consumer** (Playground) on the project.

---

## References
- [What is Microsoft Entra Agent ID?](https://learn.microsoft.com/entra/agent-id/what-is-microsoft-entra-agent-id) (Preview)
- [Manage agent identities in your organization](https://learn.microsoft.com/entra/agent-id/manage-agent-identities-admin) (disable: individual / blueprint / tenant-wide)
- [Conditional Access for agents](https://learn.microsoft.com/entra/identity/conditional-access/agent-id)
- [Foundry agent identity concepts](https://learn.microsoft.com/azure/ai-foundry/agents/concepts/agent-identity)
- [MCP server authentication (Foundry)](https://learn.microsoft.com/azure/ai-foundry/agents/how-to/mcp-authentication)
- [Microsoft Entra OBO flow](https://learn.microsoft.com/entra/identity-platform/v2-oauth2-on-behalf-of-flow)
- Repo: [`../README.md`](../README.md#governance-entra-agent-id)

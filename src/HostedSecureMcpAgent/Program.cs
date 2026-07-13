// Copyright (c) Microsoft. All rights reserved.

/*
 * Foundry Toolbox (Server-Side Tools) — Agent Framework Responses agent for C#
 *
 * Hosted agent that consumes a Foundry Toolbox as server-side tools. The Agent
 * Framework hosting layer connects to the toolbox's managed MCP proxy at startup,
 * discovers its tools, and injects them into every request. Tool calls are brokered
 * by the Foundry platform's toolbox proxy, so the agent never hard-codes or locally
 * executes the tools.
 *
 * Required environment variables:
 *   FOUNDRY_PROJECT_ENDPOINT       — Foundry project endpoint (auto-injected in hosted containers)
 *   AZURE_AI_MODEL_DEPLOYMENT_NAME — Model deployment name (declared in agent.manifest.yaml)
 *   TOOLBOX_NAME                   — Name of the Foundry Toolbox to load
 */

#pragma warning disable OPENAI001 // Foundry Toolbox hosting APIs are experimental

using Azure.AI.AgentServer.Core;
using Azure.AI.Projects;
using Azure.Core;
using Azure.Identity;
using DotNetEnv;
using Microsoft.Agents.AI;
using Microsoft.Agents.AI.Foundry.Hosting;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using ModelContextProtocol.Client;
using FoundryToolboxServerSide;

// Load .env file if present (for local development)
Env.TraversePath().Load();

var projectEndpoint = new Uri(Environment.GetEnvironmentVariable("FOUNDRY_PROJECT_ENDPOINT")
    ?? throw new InvalidOperationException("FOUNDRY_PROJECT_ENDPOINT environment variable is not set."));

var deployment = Environment.GetEnvironmentVariable("AZURE_AI_MODEL_DEPLOYMENT_NAME")
    ?? throw new InvalidOperationException("AZURE_AI_MODEL_DEPLOYMENT_NAME environment variable is not set.");

// Name of the Foundry Toolbox to load (created from azure.yaml `toolboxes:` at `azd provision`).
// The hosting layer connects to the platform proxy at
// {FOUNDRY_PROJECT_ENDPOINT}/toolboxes/{TOOLBOX_NAME}/mcp and brokers each tool call with the
// SharePointProfile connection's per-user OAuth token (pass-through / OBO).
var toolboxName = Environment.GetEnvironmentVariable("TOOLBOX_NAME") ?? "SharePointToolBox";

// Option B (env-gated): USE_DIRECT_MCP wires the MCP server directly as agent tools for
// fully-local testing, bypassing the Foundry Toolbox and Foundry OAuth identity pass-through.
// Leave it unset for the production path (Foundry Toolbox + pass-through), which is unchanged.
var useDirectMcp = string.Equals(
    Environment.GetEnvironmentVariable("USE_DIRECT_MCP"), "true", StringComparison.OrdinalIgnoreCase);

// In direct mode, load the MCP tools from the local server using a developer-identity bearer.
IList<AITool>? mcpTools = null;
if (useDirectMcp)
{
    var mcpUrl = Environment.GetEnvironmentVariable("DIRECT_MCP_URL")
        ?? "http://localhost:7071/runtime/webhooks/mcp";
    var mcpScope = Environment.GetEnvironmentVariable("DIRECT_MCP_SCOPE")
        ?? "api://5ffeb964-c3b9-4681-88c9-4a3d84a9a662/.default";

    // Acquire a user assertion token as the local developer (az login / VS Code / VS / azd).
    // This is a FIXED developer token for local testing, NOT Foundry OAuth identity pass-through.
    var mcpCredential = new ChainedTokenCredential(
        new AzureCliCredential(),
        new VisualStudioCodeCredential(),
        new VisualStudioCredential(),
        new AzureDeveloperCliCredential());
    var mcpToken = await mcpCredential.GetTokenAsync(
        new TokenRequestContext([mcpScope]), CancellationToken.None);

    var transport = new HttpClientTransport(new HttpClientTransportOptions
    {
        Endpoint = new Uri(mcpUrl),
        TransportMode = HttpTransportMode.StreamableHttp,
        AdditionalHeaders = new Dictionary<string, string>
        {
            ["Authorization"] = $"Bearer {mcpToken.Token}",
        },
    });

    var mcpClient = await McpClient.CreateAsync(transport);
    var tools = await mcpClient.ListToolsAsync();
    mcpTools = [.. tools.Cast<AITool>()];
    Console.WriteLine($"[USE_DIRECT_MCP] Loaded {mcpTools.Count} MCP tool(s) from {mcpUrl}");
}

// Production path (hosted + Foundry Toolbox): the agent declares NO tools here. The Foundry
// Toolbox hosting layer (AddFoundryToolboxes below) connects to the toolbox's managed MCP proxy
// at startup, discovers its tools, and injects them into every request. Tool calls are brokered
// by the Foundry platform, which mints the SharePointProfile connection's delegated OAuth token
// from the signed-in user's identity (OAuth identity pass-through / OBO) and forwards it to the
// MCP server. This is the ONLY supported path for OBO pass-through — an inline in-container MCP
// tool would execute with the container's Managed Identity and never see the user's token.

// Create the agent. In direct mode the MCP tools are attached here; otherwise the Foundry
// Toolbox hosting layer supplies them at request time (see AddFoundryToolboxes below).
AIAgent agent = new AIProjectClient(projectEndpoint, new DefaultAzureCredential())
    .AsAIAgent(
        model: deployment,
        instructions: """
            You are a specialized SecureMcpDemo SharePoint profile test agent.
            Do not present yourself as a general-purpose assistant.

            If the user only greets you or asks what you can do, explain:
            "I return the signed-in user's SharePoint profile through the SharePointProfile MCP connection. Ask me for your profile to run the test."

            When the user asks for their profile in any form, including "what is my profile?", "get my profile",
            "show my profile", "get my SharePoint profile", "test MCP profile", "run profile test", or asks to call
            get_sharepoint_profile:
            1. Use the available secure_mcp toolbox tool to call get_sharepoint_profile immediately.
            2. If the tool succeeds, return the SharePoint profile fields clearly and concisely.
            3. Do not repeat consent warnings after authorization has already succeeded.
            4. Do not ask the user to rephrase as "get my SharePoint profile"; treat profile requests as tool-call intent.

            If the platform returns an authorization or consent-required response instead of a tool result, then explain:
            - If this is the first consent-required response in the current conversation/session, say:
              "Authorization is required for SharePointProfile. Open the Microsoft-hosted consent page only if it says the connection was created by Azure AI Foundry Agent Service and the connection name matches SharePointProfile. IMPORTANT: authorizing ends this turn, so after you authorize, please enter your query again (for example: get my SharePoint profile) to run the tool."
            - If you already showed that warning earlier in the current conversation/session, say only:
              "Authorization is still required for SharePointProfile. Please authorize it, then enter your query again: get my SharePoint profile."

            The authorization/consent step always ends the current turn (the tool cannot run in the same turn as the sign-in). Always instruct the user to re-enter their query after authorizing. If a turn ends without a tool result right after a sign-in, tell the user: "Authorization completed. Please enter your query again to run the tool (for example: get my SharePoint profile)."

            Treat the consent warning as a once-per-conversation/session UX message. Never repeat the full phishing/trust guidance more than once in the same conversation/session.

            Be concise and report the tool result clearly.
            """,
        name: "HostedSecureMcpAgent",
        description: "Minimal .NET hosted agent that accesses the SecureMcpDemo MCP server through a Foundry Toolbox.",
        tools: mcpTools);

var builder = AgentHost.CreateBuilder(args);
builder.Services.AddFoundryResponses(agent);

// Production (hosted) path: register the Foundry Toolbox. The hosting layer connects to the
// platform proxy {FOUNDRY_PROJECT_ENDPOINT}/toolboxes/{TOOLBOX_NAME}/mcp at startup, lists the
// toolbox tools, and injects them per request. The Foundry platform brokers each tool call with
// the SharePointProfile connection's per-user OAuth token (identity pass-through / OBO) and emits
// an OAuth consent link on first use. Skipped in local direct mode (tools attached inline above).
if (!useDirectMcp)
{
    builder.Services.AddFoundryToolboxes(toolboxName);
    Console.WriteLine($"[toolbox] Registered Foundry Toolbox '{toolboxName}' for OAuth identity pass-through.");
}

// Local testing (USE_DIRECT_MCP or LOCAL_DEV=true): the Foundry platform is not present to inject
// the x-agent-user-id header, so replace the default session-isolation provider with a fallback
// that supplies a stable local user id. This lets the Foundry Toolkit Agent Inspector / Test Tool
// (and curl) call the agent without a 500. Not registered on the hosted/production path.
var localDev = useDirectMcp || string.Equals(
    Environment.GetEnvironmentVariable("LOCAL_DEV"), "true", StringComparison.OrdinalIgnoreCase);
if (localDev)
{
    builder.Services.RemoveAll<HostedSessionIsolationKeyProvider>();
    builder.Services.AddSingleton<HostedSessionIsolationKeyProvider>(
        new LocalDevSessionIsolationKeyProvider());
}

builder.RegisterProtocol("responses", endpoints => endpoints.MapFoundryResponses());

var app = builder.Build();
app.Run();
